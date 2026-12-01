# Requirements Traceability — AlloOps

| Requirement | Implementation | Verification |
|---|---|---|
| 1. Google Sheets as primary UI & data store | 7 sheets initialized by `setupSystem()` in `src/02_Setup.js` | `tests/integration.test.js` (Setup) |
| 2. Mandatory 4 dummy tasks (Daily, 7d, 15d, 30d) | `DEFAULT_TASKS` in `src/00_Constants.js` (`TASK-001`..`TASK-004`) | `tests/integration.test.js` (Setup) |
| 3. Configurable employees/tasks/frequencies/windows | `Task_Master` (`Initial_Due_Date`, `Action_Window_Days`) & `Configuration` | `src/03_RecurrenceEngine.js` |
| 4. Recurrence engine (IST, working days, holidays, modes) | `FIXED_SCHEDULE` & `COMPLETION_BASED`, `Available_From` non-overlap | `tests/unit.test.js`, `tests/integration.test.js` |
| 5. Role-based employee & manager operating views | `EmployeeSidebar.html` (per-user email-locked), `Employee_Dashboard` (4 sections, manager-controlled `B2`), `Manager_Dashboard`, `ManagerSidebar.html` | `tests/integration.test.js` (Role & Isolation tests) |
| 6. Daily WhatsApp & overdue evidence verification | `SELF_CONFIRMATION`, `TICKET_ID`, `EVIDENCE_REQUIRED`, `REQUIRE_EVIDENCE_ON_OVERDUE` (`TRUE`/`FALSE`), Drive upload + approve/reject | `tests/integration.test.js` (Test 3, Overdue Policy tests) |
| 7. Centralized Manager Dashboard, Ack & SLA Escalation | `Manager_Dashboard`, `acknowledgeOverdueCycle()`, `runSLAMonitor()` (including `EVIDENCE_SUBMITTED` review SLA) | `tests/integration.test.js` (Tests 4–7, P0 SLA tests) |
| 8. Duplicate prevention, LockService & Auth hardening | Deterministic `Cycle_ID`, `withScriptLock()`, pre-send `ScriptProperties` marker, trusted pre-edit auth state | `tests/integration.test.js` (Test 8, P0 Security & SLA tests) |
| 9. Demonstration mode & isolated live test runner | `DEMO_MODE`, `DRY_RUN_MODE`, `getNowForMode()`, `09_LiveTestRunner.js` (`BATCH_1`–`BATCH_4`) | `tests/integration.test.js` (P1 Isolation & LiveTestRunner tests) |
