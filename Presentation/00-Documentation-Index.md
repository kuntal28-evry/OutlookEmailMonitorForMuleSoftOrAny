# OutlookEmailMonitor — documentation index

This package explains the existing PowerShell POC from business requirements
through operational code. It was prepared from the repository as it exists;
it does not imply production readiness.

## Recommended reading order

1. [Business requirements and mini BRD](./01-Business-Requirements-and-Mini-BRD.md) — what the POC is intended to address.
2. [Complete solution architecture](./02-Complete-Solution-Architecture.md) — components and end-to-end flows.
3. [Source code walkthrough](./03-Complete-Source-Code-Walkthrough.md) — entry points, implementation details, and PowerShell concepts.
4. [Outlook and email processing](./04-Outlook-and-Email-Processing.md) — COM, metadata, batching, identifiers, and safe body reads.
5. [Configuration and classification](./05-Configuration-and-Classification-Engine.md) — source configuration, rules, priorities, and the separate MuleSoft evaluator.
6. [Persistence, incidents, and review](./06-Persistence-Incident-and-Review-Management.md) — durable records, duplicate protection, lifecycle, and review state.
7. [Dashboard and reporting](./07-Dashboard-and-Reporting.md) — general versus MuleSoft dashboards, seven-day filtering, actions, and local display times.
8. [Testing strategy and QA](./08-Testing-Strategy-and-QA.md) — test inventory, boundaries, and evidence limitations.
9. [Installation, execution, and troubleshooting](./09-Installation-Execution-and-Troubleshooting.md) — verified commands and operational diagnosis.
10. [Security, privacy, and operations](./10-Security-Privacy-and-Operations.md) — implemented safeguards and remaining risks.
11. [Technical presentation](./11-Technical-Architecture-Presentation.md) — five- and fifteen-minute speaker scripts.
12. [Architect-level Q&A](./12-Architect-Level-Technical-QA.md) — 60+ implementation-grounded questions and answers.
13. [Glossary and learning guide](./13-Technical-Glossary-and-Learning-Guide.md) — project terms explained simply.
14. [Project file inventory](./14-Project-File-Inventory.md) — source, scripts, configuration, tests, and existing documentation.

## Scope and evidence notes

- The package is contained in `Presentation/`, as requested in the latest
  instruction. The attachment called for a `documentation/` directory; this
  folder name follows the latest user wording instead.
- References point to repository files using relative Markdown links. Code
  behavior is described from source; tests are described from their assertions.
- Test outcomes are only stated when they were recorded in the project history
  or earlier task context. No test suite or Outlook workflow was run to prepare
  this documentation.
- Six existing Markdown files under `docs/` were inspected and left untouched.
  Some of their historical audit counts and architecture descriptions predate
  the current implementation.
- No production `state/`, `logs/`, or `reports/` file contents were read for
  this documentation task.
