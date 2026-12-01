# Deployment Guide — AlloOps

Follow these steps to deploy AlloOps to a live Google Spreadsheet:

## 1. Create the Google Spreadsheet
1. Go to [Google Sheets](https://sheets.google.com) and create a new blank spreadsheet named **`AlloOps`**.
2. Open **Extensions > Apps Script**.

## 2. Install the Code (Choose Option A or Option B)

### Option A: Using `clasp` (Recommended)
1. Copy `.clasp.json.example` to `.clasp.json` and replace `REPLACE_WITH_YOUR_APPS_SCRIPT_ID` with the Script ID from **Project Settings** in the Apps Script editor.
2. Run:
   ```bash
   npx @google/clasp login
   npx @google/clasp push
   ```

### Option B: Manual Copy-Paste
1. In the Apps Script editor, enable **Project Settings > Show "appsscript.json" manifest file in editor** and paste the contents of `src/appsscript.json`.
2. Create script files matching `src/00_Constants.js` through `src/08_TriggersAndDemo.js` and HTML files `EmployeeSidebar.html` and `ManagerSidebar.html`, pasting each file's contents.

## 3. Initialize & Authorize
1. In the Apps Script editor, select **`setupSystem`** from the function dropdown and click **Run**.
2. Complete the Google OAuth consent prompt (authorize Sheets, Drive, MailApp, and Triggers).
3. Reload the Google Spreadsheet; the **`AlloOps`** custom menu will appear.

## 4. Configure Test Emails & Install Triggers
1. Open **`Configuration`** and set **`MANAGER_EMAIL`** and **`LEADERSHIP_EMAILS`** to your own test email addresses.
2. Update **`Task_Master`** `Employee_Email` cells (`D2:D5`) to your test addresses.
3. Set **`DRY_RUN_MODE`** to **`FALSE`** only when ready to send real test emails (leave `TRUE` for silent logging).
4. Click **`AlloOps > Admin & Setup > Install Time-Driven Triggers`** to install the 15-minute SLA monitor and daily 08:30 IST cycle generator.

## 5. Run Live Tests & Manual End-to-End Verification Checklist
1. **Batched Live Integration Suite (Demo/Dry-Run)**:
   - Run **`AlloOps > Demo & Testing > Run Test Batch 1`** through **`Run Test Batch 4`** (or **`Resume Remaining Test Batches`**), then **`View Consolidated Test Report`**.
   - Each batch runs in isolated `LTEST-<id>` records with `DRY_RUN_MODE=TRUE` forced, preserves live and manual `DEMO-*` records, and auto-recovers configuration if interrupted.
2. **Manual Real-Account & Gmail Verification**:
   - Confirm `Configuration` has your real test `MANAGER_EMAIL`, `LEADERSHIP_EMAILS`, and `Task_Master` employee emails.
   - If testing from a consumer `@gmail.com` account where `Session.getActiveUser().getEmail()` is blank, temporarily set `ALLOW_UNAUTHENTICATED_EDIT_FALLBACK` to `TRUE` in `Configuration` (keep `FALSE` for Google Workspace).
   - Set `DRY_RUN_MODE` to `FALSE` only when ready to verify real Gmail delivery on an isolated `Is_Demo=TRUE` cycle, then restore `DRY_RUN_MODE=TRUE` before sharing if needed.
   - Verify `Employee_Dashboard` separates actionable tasks (`Due_Date <= today`) from upcoming future cycles, and verify `Manager Review Sidebar` Drive links open cleanly.

## 6. Share for Submission
1. Click **Share** in Google Sheets and grant
   **Editor** access to the authorized reviewer
   or hiring team as instructed.
2. Confirm `DRY_RUN_MODE` and `Task_Master` emails are set appropriately before sharing.
