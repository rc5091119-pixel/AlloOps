# AlloOps — Recurring Task Tracking & Escalation Automation System

AlloOps is a Google Sheets and Google Apps Script automation system built for the **Allo Innoware AI Operations / Founder's Office** assignment. It manages recurring employee tasks (Daily, 7-day, 15-day, 30-day, and custom intervals), provides a single-point employee operating dashboard, captures Ticket IDs and daily WhatsApp completion evidence, monitors SLAs via time-driven triggers, alerts managers, records manager acknowledgements, and escalates unresolved issues to leadership.

## Key Features
- **7-Sheet Architecture**: `Employee_Dashboard`, `Manager_Dashboard`, `Task_Master`, `Task_Cycles`, `Notification_Log`, `Audit_Log`, and `Configuration`.
- **Idempotent Initialization**: `setupSystem()` safely initializes sheets, headers, validations, formatting, Drive evidence folder, and default tasks without overwriting operational data.
- **Recurrence Engine**: Supports `WORKING_DAILY` and `INTERVAL_DAYS` (7, 15, 30, or custom) in `Asia/Kolkata` timezone, skipping weekends and configured holidays, with `FIXED_SCHEDULE` (default) and `COMPLETION_BASED` modes.
- **Single-Point Employee Workflow**: Employees view pending/overdue tasks and submit Ticket IDs, daily self-confirmations, or screenshot evidence from `Employee_Dashboard` or the `Employee Action Sidebar`.
- **Daily WhatsApp Completion**: Supports both `SELF_CONFIRMATION` and `EVIDENCE_REQUIRED` (deterministic verification code + Google Drive screenshot upload + manager approve/reject workflow).
- **SLA & Escalation Automation**: 4:00 PM optional reminder, 5:00 PM deadline, same-day manager alert, 60-minute manager acknowledgement SLA, 11:00 AM next-working-day resolution SLA, and duplicate-safe `MailApp` notifications.
- **Safe Demonstration Mode**: Isolated `Is_Demo=TRUE` records, simulated timestamps, accelerated SLA windows, and `DRY_RUN_MODE=TRUE` by default.

## Quick Start (Local Tests)
```bash
npm test
```
See [DEPLOYMENT_GUIDE.md](DEPLOYMENT_GUIDE.md) to deploy to a live Google Spreadsheet.
