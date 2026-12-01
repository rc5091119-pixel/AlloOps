# Deployment Guide — AlloOps

Follow these steps to deploy or update AlloOps on a Google Spreadsheet (never reset or recreate an existing live spreadsheet):

## 1. Install or Update Code (`clasp`)
1. Copy `.clasp.json.example` to `.clasp.json` and set your Apps Script `scriptId`.
2. Run:
   ```bash
   npx @google/clasp login
   npx @google/clasp push
   ```
   *(Or paste `src/*.js`, `src/appsscript.json`, `EmployeeSidebar.html`, and `ManagerSidebar.html` manually in **Extensions > Apps Script**.)*

## 2. Non-Destructive Initialization / Migration
1. Reload the Google Spreadsheet (as the configured Manager).
2. Run **`AlloOps > Admin & Setup > Setup / Initialize System`** (or `setupSystem()` in Apps Script) to non-destructively append any new columns (`Initial_Due_Date`, `Action_Window_Days`, `Available_From`), backfill defaults, sync `ALLOOPS_TRUSTED_AUTH_STATE`, and refresh dashboards.
3. Run **`AlloOps > Admin & Setup > Migrate Missing Config`** if upgrading an older `Configuration` sheet (e.g., to append `REQUIRE_EVIDENCE_ON_OVERDUE = TRUE`).

## 3. Configure Emails & Install Triggers
1. In **`Configuration`**, set **`MANAGER_EMAIL`** and **`LEADERSHIP_EMAILS`** to valid email addresses. Keep **`ALLOW_UNAUTHENTICATED_EDIT_FALLBACK = FALSE`** for Google Workspace accounts.
2. In **`Task_Master`**, verify `Employee_Email` (`D2:D5`) matches each employee's authenticated Google account email.
3. Run **`AlloOps > Admin & Setup > Install Time-Driven Triggers`** to install the 15-minute `scheduledRunSLAMonitor` and daily `08:30` IST `scheduledGenerateCycles` triggers, then verify them under **Apps Script > Triggers**.

## 4. Isolated Live Integration Tests & Two-Account Verification
1. Run **`AlloOps > Demo & Testing > Run Test Batch 1`** through **`Run Test Batch 4`** (or **`Resume Remaining Test Batches`**), then **`View Consolidated Test Report`**.
   - Each batch creates isolated `LTEST-<id>` task definitions/cycles, forces `DRY_RUN_MODE=TRUE` (no real emails), and cleans up all temporary rows.
2. Perform two-account manual verification (Manager account + Employee account) to confirm `Employee_Dashboard!B2` is manager-only, `Employee Action Sidebar` shows only the employee's own overdue/pending/rejected/review/upcoming tasks, and `DRY_RUN_MODE=FALSE` sends real alerts only when intentionally enabled.
