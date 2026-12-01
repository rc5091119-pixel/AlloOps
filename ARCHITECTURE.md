# System Architecture — AlloOps

## Overview
AlloOps is a serverless Google Apps Script application bound to a Google Spreadsheet. All state lives in Google Sheets, screenshot evidence lives in a private Google Drive folder (`AlloOps_Evidence`), and notifications are sent via `MailApp` on a 15-minute time-driven trigger.

## Module Layout (`src/`)
- `00_Constants.js`: Sheet names, column headers, status enums, colors, default config, and mandatory dummy tasks.
- `01_Utils.js`: `Asia/Kolkata` (IST) date/time math, working-day/holiday calendar, config loader, deterministic ID/code generators, `LockService` wrapper, and `Audit_Log` / `Notification_Log` writers.
- `02_Setup.js`: Idempotent `setupSystem()` that creates sheets, headers, validations, conditional formatting, and the Drive evidence folder.
- `03_RecurrenceEngine.js`: Cycle generation for `WORKING_DAILY` and `INTERVAL_DAYS` (`FIXED_SCHEDULE` and `COMPLETION_BASED`).
- `04_CompletionService.js`: Role authorization, Ticket ID regex validation, self-confirmation, Drive evidence upload, and manager approve/reject workflow.
- `05_EmployeeDashboard.js`: Builds `Employee_Dashboard` with employee filter, actionable queue, and read-only history.
- `06_ManagerDashboard.js`: Builds `Manager_Dashboard` with KPIs, employee-wise summary, overdue/evidence queue, and `acknowledgeOverdueCycle()`.
- `07_NotificationAndSLA.js`: `runSLAMonitor()` time-driven SLA evaluator, retry-capable `MailApp` sender, and dry-run logger.
- `08_TriggersAndDemo.js`: `onOpen()` menu, `onEdit()` inline completion handler, trigger installer, demo mode helpers, and `runLiveIntegrationTests()`.
- `EmployeeSidebar.html` / `ManagerSidebar.html`: Interactive Apps Script sidebars.

## Reliability, Security & Known Limitations
1. **Concurrency**: All state-mutating entry points execute inside `LockService.getScriptLock()` (`withScriptLock`).
2. **At-Least-Once Email Semantics**: Sending an email via `MailApp` and recording `Manager_Alert_Sent` / `Notification_Log` are two separate operations. AlloOps checks both `Task_Cycles` flags and `Notification_Log` before sending to minimize duplicates, but cannot mathematically guarantee exactly-once delivery if a script crashes immediately after `MailApp.sendEmail()` returns.
3. **Google Sheets Access-Control Limitations**: Hidden sheets and protected ranges deter accidental edits, but anyone granted **Editor** access to the spreadsheet can technically inspect all sheets. True row-level privacy requires separate per-employee spreadsheets or a backend database (explicitly out of scope).
4. **WhatsApp Verification Limitation**: Neither a checkbox, verification code, nor uploaded screenshot independently proves WhatsApp server delivery. `EVIDENCE_REQUIRED` provides an auditable human-reviewable trail; official WhatsApp Business Cloud API webhook verification is documented as a future extension.
