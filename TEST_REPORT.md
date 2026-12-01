# Test Report — AlloOps

## 1. Local Automated Tests (`npm test`)
Executed via Node.js (`node --test tests/unit.test.js tests/integration.test.js`) against the production `src/*.js` modules using `tests/gasMock.js`.

- **Result**: **21 / 21 passed** (0 failed, 0 skipped).
- **Unit Tests (`tests/unit.test.js`)**: 6/6 passed
  - IST date/time parsing and formatting (timezone-independent)
  - Working days and holiday skipping
  - Recurrence calculations (`WORKING_DAILY`, 7-day, 15-day, 30-day, custom 10-day)
  - Deterministic `Cycle_ID` and `Verification_Code` generation
  - Resolution deadline calculation (`11:00` AM IST next configured working day)
  - Google Sheets `Date`-coerced `17:00` IST `normalizeTimeString()` & `normalizeDateString()`
- **Mocked Integration Tests (`tests/integration.test.js`)**: 15/15 passed
  - Idempotent `setupSystem()` & 4 mandatory dummy tasks (`ALLOW_UNAUTHENTICATED_EDIT_FALLBACK=FALSE` default)
  - **Tests 1–8** (Recurring cycle, Single-point inline edit, Daily self & evidence approve/reject, Same-day manager alert, Manager ack preserving `OVERDUE`, Leadership escalation 60m & 11:00 AM next working day, Duplicate prevention)
  - **Additional Edge Cases & Regressions**:
    - Non-reentrant `LockService` safety, Employee assignment sync & unauthorized `Task_Master` revert, Deadline inspection & repair (`2026-11-30T17:00:00+05:30`), Trigger wrapper event isolation, `DRY_RUN` / `SENT` separation & `PropertiesService` recovery, Public sidebar auth & evidence sharing warnings, Sidebar `Date` JSON serialization, Advanced Drive API v3 (`drive.file`), and Batched live test runner isolation/resumability/timeout recovery.

## 2. Live Google Apps Script Integration Tests (`src/09_LiveTestRunner.js`)
- Divided into **4 independent batches** under **AlloOps > Demo & Testing** (`Batch 1`–`Batch 4`, plus `Resume Remaining Test Batches`, `View Consolidated Test Report`, `Clear Saved Test Results`, and `Recover Interrupted Test State`).
- Each batch uses a unique `LTEST-<id>` prefix, forces `DRY_RUN_MODE=TRUE`, snapshots/restores `Configuration` via `PropertiesService`, preserves live & manual `DEMO-*` records, and persists results for resumability.
- **Status**: **Ready for batched live execution** on the bound Google Spreadsheet (not executed from local sandbox).
