# Test Report — AlloOps

## 1. Local Automated Tests (`npm test`)
Executed via Node.js (`node --test tests/unit.test.js tests/integration.test.js`) against the production `src/*.js` modules using `tests/gasMock.js`.

- **Result**: **46 / 46 passed** (0 failed, 0 skipped).
- **Unit Tests (`tests/unit.test.js`)**: 8/8 passed
  - IST date/time parsing and formatting (timezone-independent)
  - Working days and holiday skipping
  - Recurrence calculations (`WORKING_DAILY`, 7-day, 15-day, 30-day, custom 10-day)
  - Deterministic `Cycle_ID` and `Verification_Code` generation
  - Resolution deadline calculation (`11:00` AM IST next configured working day)
  - Google Sheets `Date`-coerced `17:00` IST `normalizeTimeString()` & `normalizeDateString()`
  - `classifyCycleForDashboard()` (`COMPLETED`, `EVIDENCE_PENDING`, `OVERDUE`, `DUE_TODAY`, `PENDING`, `UPCOMING`)
  - `normalizeBooleanConfigString()` & `parseBooleanConfig()` (Boolean `true`/`false` and string `'TRUE'`/`'FALSE'`)
- **Mocked Integration Tests (`tests/integration.test.js`)**: 38/38 passed
  - Idempotent `setupSystem()` & 4 mandatory dummy tasks (`ALLOW_UNAUTHENTICATED_EDIT_FALLBACK=FALSE` default)
  - **Tests 1–8** (Recurring cycle, Single-point inline edit, Daily self & evidence approve/reject, Same-day manager alert, Manager ack preserving `OVERDUE`, Leadership escalation 60m & 11:00 AM next working day, Duplicate prevention)
  - **Security & Authorization Regressions**: Role-based menus & sidebars, fail-closed anonymous rejection, trusted pre-edit `ScriptProperties` auth baseline preventing `MANAGER_EMAIL` single-cell and multi-cell self-promotion, rejection of cycles with missing/invalid `Employee_Email`, and manager-only public admin functions
  - **Notification & SLA Regressions**: `EVIDENCE_SUBMITTED` review/resolution SLA escalation, duplicate-email prevention when `appendNotificationLog()` fails after `MailApp.sendEmail()` succeeds, and `Notification_Log` recovery
  - **Recurrence & Action Window Regressions**: `Initial_Due_Date`, `Action_Window_Days` (`1`/`7`/`15`/`30`), `Available_From` boundary & timestamp non-overlap, `FIXED_SCHEDULE` catch-up with multiple overdue cycles, `COMPLETION_BASED` approval gating & `AWAITING COMPLETION` notes, and `LIVE`/`DEMO` clock isolation
  - **Dashboard & Diagnostic Regressions**: 4-section dashboards, dynamic section formatting reset (`gasMock.js` format tracking), concurrent-user `Employee_Dashboard!B2` isolation & `UserProperties` sidebar filters, `EmployeeSidebar` Overdue/Rejected/Pending/Review/Upcoming sections, `diagnoseAssignmentMismatches()`, and `reassignCycleOwnership()`
  - **Batched Live Test Runner Regression**: All 4 isolated batches (`BATCH_1`–`BATCH_4`) passing independently against pre-existing demo state with zero leaked rows and zero emails sent

## 2. Live Google Apps Script Integration Tests (`src/09_LiveTestRunner.js`)
- Divided into **4 independent batches** under **AlloOps > Demo & Testing** (`Batch 1`–`Batch 4`, plus `Resume Remaining Test Batches`, `View Consolidated Test Report`, `Clear Saved Test Results`, and `Recover Interrupted Test State`).
- Each batch creates isolated `LTEST-<id>` task definitions and cycles, forces `DRY_RUN_MODE=TRUE`, snapshots/restores `Configuration` via `PropertiesService`, tests both leadership escalation branches in `BATCH_4`, invalidates stale results on version change (`LIVE_TEST_VERSION=2.0.0`), and cleans up all temporary rows.
- **Status**: **Ready for batched live execution** on the bound Google Spreadsheet (not executed from local sandbox).
