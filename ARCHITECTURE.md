# System Architecture — AlloOps

## Overview
AlloOps is a serverless Google Apps Script application bound to a Google Spreadsheet. All state lives in Google Sheets, screenshot evidence lives in a private Google Drive folder (`AlloOps_Evidence`), and notifications are sent via `MailApp` on a 15-minute time-driven trigger.

## Module Layout (`src/`)
- `00_Constants.js`: Sheet names, column headers, status enums, colors, default config, and mandatory dummy tasks.
- `01_Utils.js`: `Asia/Kolkata` (IST) date/time math, `getNowForMode()` (`LIVE` vs `DEMO` clock isolation), working-day/holiday calendar, config & boolean parsers, trusted pre-edit auth state (`ALLOOPS_TRUSTED_AUTH_STATE`), dashboard presentation reset (`resetDashboardSheetPresentation_`), cycle classification (`classifyCycleForDashboard`, `getCycleActionWindowStartMs`), `LockService` wrapper, and `Audit_Log` / `Notification_Log` writers.
- `02_Setup.js`: Idempotent `setupSystem()` and `migrateMissingConfig()` that create/backfill sheets, headers, validations, conditional formatting, protections, and the Drive evidence folder without overwriting operational data.
- `03_RecurrenceEngine.js`: Cycle generation for `WORKING_DAILY` and `INTERVAL_DAYS` (`FIXED_SCHEDULE` and `COMPLETION_BASED`), `Initial_Due_Date`, `Action_Window_Days` / `Available_From`, overdue evidence policy upgrades, `diagnoseAssignmentMismatches()`, and `reassignCycleOwnership()`.
- `04_CompletionService.js`: Role authorization (`assertEmployeeAuthorized_`, `assertManagerAuthorized_`), backend actionability guard (`assertCycleActionableNow_`), Ticket ID regex validation, self-confirmation, Drive v3 evidence upload, and manager approve/reject workflow.
- `05_EmployeeDashboard.js`: Builds the 4-section `Employee_Dashboard` (manager-controlled `B2` filter) and powers `getEmployeeSidebarData()` (strict email-locked employee view + `UserProperties` per-user manager filter).
- `06_ManagerDashboard.js`: Builds the 4-section `Manager_Dashboard` with KPIs, employee-wise summary, overdue/evidence queue, active/upcoming/completed sections, and `acknowledgeOverdueCycle()`.
- `07_NotificationAndSLA.js`: `runSLAMonitor()` time-driven SLA evaluator (including `EVIDENCE_SUBMITTED` review/resolution SLA), separated transmission vs post-send logging (`sendEmailWithRetry_`, `recoverPendingNotificationLogs_`), and dry-run logger.
- `08_TriggersAndDemo.js`: Role-based `onOpen()` menu, `handleSheetEdit()` (`Configuration`, `Task_Master`, `Employee_Dashboard`), trigger installer/verifier, demo mode helpers, and `runLiveIntegrationTests()`.
- `09_LiveTestRunner.js`: Isolated 4-batch live integration test runner (`LTEST-<id>`), versioned result storage, and timeout recovery.
- `EmployeeSidebar.html` / `ManagerSidebar.html`: Interactive Apps Script sidebars.

## Reliability, Security & Known Limitations
1. **Concurrency**: All state-mutating entry points execute inside `LockService.getScriptLock()` (`withScriptLock`).
2. **Pre-Edit Authorization Baseline**: `Configuration` edits (single-cell and multi-cell pastes) are validated against `ALLOOPS_TRUSTED_AUTH_STATE` in `ScriptProperties` so unauthorized users cannot self-promote via `MANAGER_EMAIL`, `LEADERSHIP_EMAILS`, or `ALLOW_UNAUTHENTICATED_EDIT_FALLBACK`.
3. **Mail Delivery & Post-Send Logging**: `MailApp.sendEmail()` is separated from `appendNotificationLog()`. Once `MailApp.sendEmail()` returns, a durable `ScriptProperties` marker prevents resends even if `appendNotificationLog()` fails; pending logs are recovered on the next `runSLAMonitor()` run. External transmission ambiguity (e.g., an unhandled network timeout inside `MailApp.sendEmail()` itself after SMTP handoff) remains an inherent distributed-systems limitation.
4. **Google Sheets Access-Control Limitations**: Hidden sheets, protected ranges, and `onEdit` reverts deter unauthorized edits, but anyone granted **Editor** access to a shared Google Spreadsheet or bound Apps Script project can technically inspect raw sheets or script code. True row-level confidentiality requires separate per-employee interfaces or a backend database outside a shared spreadsheet.
5. **WhatsApp Verification Limitation**: Neither a checkbox, verification code, nor uploaded screenshot independently proves WhatsApp server delivery; `EVIDENCE_REQUIRED` provides an auditable human-reviewable trail.
