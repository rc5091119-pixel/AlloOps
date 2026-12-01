# AlloOps — Recurring Task Tracking & Escalation Automation System

AlloOps is a Google Sheets and Google Apps Script automation system built for the **Allo Innoware AI Operations / Founder's Office** assignment. It manages recurring employee tasks (Daily, 7-day, 15-day, 30-day, and custom intervals), provides role-based employee and manager interfaces, captures Ticket IDs and daily WhatsApp completion evidence, monitors SLAs via time-driven triggers, alerts managers, records manager acknowledgements, and escalates unresolved issues to leadership.

## Key Features
- **7-Sheet Architecture**: `Employee_Dashboard`, `Manager_Dashboard`, `Task_Master`, `Task_Cycles`, `Notification_Log`, `Audit_Log`, and `Configuration`.
- **Idempotent Initialization & Safe Migration**: `setupSystem()` and `migrateMissingConfig()` safely initialize and backfill missing headers/keys (`Initial_Due_Date`, `Action_Window_Days`, `Available_From`, `REQUIRE_EVIDENCE_ON_OVERDUE`) without overwriting operational data.
- **Recurrence Engine & Action Windows**: Supports `WORKING_DAILY` and `INTERVAL_DAYS` (7, 15, 30, or custom) in `Asia/Kolkata` timezone, skipping weekends and configured holidays for `WORKING_DAILY` tasks, with `FIXED_SCHEDULE` (catch-up + always 1 future `UPCOMING` cycle) and `COMPLETION_BASED` (generates next cycle only after `COMPLETED` / `EVIDENCE_VERIFIED`) modes, `Initial_Due_Date` anchoring, and non-overlapping `Action_Window_Days` / `Available_From` boundaries.
- **Role-Based Operating Interfaces**:
  - **Employees** use **AlloOps > Employee Action Sidebar** (strictly filtered by authenticated `Employee_Email`, showing Overdue/Rejected, Pending/Active, Awaiting Manager Review, and Upcoming sections).
  - **Managers** control the shared `Employee_Dashboard!B2` filter, `Manager_Dashboard`, **Manager Review Sidebar**, `Task_Master`, `Configuration`, and assignment diagnostics (`diagnoseAssignmentMismatches()`).
- **Overdue Evidence Policy (`REQUIRE_EVIDENCE_ON_OVERDUE`)**: When `TRUE` (default), overdue `SELF_CONFIRMATION` tasks require screenshot evidence with verification code, and overdue `TICKET_ID` tasks require **both** a valid Ticket ID and screenshot evidence with verification code; when `FALSE`, original proof requirements are preserved.
- **SLA & Escalation Automation**: 4:00 PM optional reminder, 5:00 PM deadline, same-day manager alert, 60-minute manager acknowledgement SLA, 11:00 AM next-working-day resolution SLA (including `EVIDENCE_SUBMITTED` awaiting manager approval), and duplicate-safe `MailApp` delivery with post-send log recovery.
- **Safe Demonstration & Isolated Live Testing**: Isolated `Is_Demo=TRUE` records, `LIVE`/`DEMO` clock isolation (`getNowForMode`), `DRY_RUN_MODE=TRUE`, and 4 isolated live test batches (`LTEST-<id>`).

## Quick Start (Local Tests)
```bash
npm test
```
Current automated test suite: **46/46 passing** (`8` unit tests + `38` mocked integration tests). See [DEPLOYMENT_GUIDE.md](DEPLOYMENT_GUIDE.md) to deploy to a live Google Spreadsheet.
