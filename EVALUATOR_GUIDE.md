# Evaluator Guide — AlloOps (Submission Copy)

This guide explains how hiring evaluators can independently configure and verify AlloOps on the dedicated submission copy of the Google Spreadsheet without modifying source code.

---

## 1. Opening the Shared Spreadsheet
1. Open the shared **AlloOps Submission Copy** Google Spreadsheet link provided to you while signed in to your Google account.
2. Wait 5–10 seconds for the custom **`AlloOps`** menu to appear in the top toolbar.

---

## 2. Authorizing Google Apps Script & Opening the Wizard
1. On the designated **AlloOps Submission Copy**, **`AlloOps > Open Evaluator Setup Wizard`** is visible in the menu even if Google Sheets' initial simple `onOpen()` trigger cannot read an external consumer `@gmail.com` email address.
2. Click **`AlloOps > Open Evaluator Setup Wizard`**.
3. The first time you click it, Google Apps Script prompts **"Authorization Required"** (this explicit user invocation grants OAuth authorization so the server-side wizard can verify your Google account email).
4. Click **Continue**, select your Google account, and grant the requested permissions (Google Sheets, narrow `drive.file` Drive evidence folder access, Gmail/MailApp notifications, and time-driven triggers).
   - If a **"Google hasn't verified this app"** screen appears (normal for unverified project scripts), click **Advanced > Go to AlloOps (unsafe) > Allow**.
5. After granting authorization, click **`AlloOps > Open Evaluator Setup Wizard`** again if the sidebar did not open automatically.

---

## 3. Initializing the Evaluation Environment
1. In the **Evaluator Setup Wizard** sidebar, verify the **Signed in as** line shows your Google account email.
2. Enter your test Manager, Leadership, and Employee email addresses (see Section 4) and click **Initialize Evaluation Environment**.
3. Once initialization completes, **reload the Google Spreadsheet** so your **`AlloOps`** menu updates to show full Manager, Demo & Testing, and Admin options.

> **Trigger Ownership**: If you leave **Install 15-min SLA Monitor & daily 08:30 IST triggers** checked, the time-driven triggers are installed **idempotently** and owned by the Google account that ran the Wizard. Re-running the Wizard replaces prior AlloOps triggers cleanly without duplicates.

---

## 4. Configuring Manager, Employee & Leadership Emails
In the **Evaluator Setup Wizard**:
- **Manager Email**: Receives overdue manager alerts and can approve/reject evidence in the **Manager Review Sidebar**.
- **Leadership Emails**: Comma-separated list of one or more email addresses that receive leadership escalations when Manager Acknowledgement SLA (`60` min) or Resolution SLA (`11:00` AM next working day) is breached.
- **Employee A / B / C Emails**:
  - You can use **your own Google account** for all three if evaluating from a single account, or assign **separate Google accounts** if testing multi-user isolation.
  - Eligible open cycles are automatically synchronized without deleting historical records or logs.
- **Separate Evidence Folder**: On first initialization, the submission copy creates its own `AlloOps_Evidence_Eval_<id>` Drive folder in your Drive so evidence uploads stay isolated from the original spreadsheet.

---

## 5. Testing Existing Assignment Requirements & Expected Results

| Requirement | How to Test | Expected Result |
|---|---|---|
| **1. 7-Sheet Setup & Mandatory Dummy Tasks** | Inspect `Task_Master`, `Task_Cycles`, `Employee_Dashboard`, `Manager_Dashboard`, `Notification_Log`, `Audit_Log`, `Configuration`. | All 7 sheets exist; `TASK-001` (Daily), `TASK-002` (7-day), `TASK-003` (15-day), and `TASK-004` (30-day) are present. |
| **2. Isolated Batched Integration Tests** | Run **`AlloOps > Demo & Testing > Run Test Batch 1`** through **`Batch 4`** (or **`Resume Remaining Test Batches`**), then **`View Consolidated Test Report`**. | **4/4 batches PASSED** using isolated `LTEST-*` records with `DRY_RUN_MODE=TRUE` and zero leaked rows. |
| **3. Single-Point Employee Completion** | Open **`AlloOps > Open Employee Action Sidebar`** as the assigned employee, enter a valid Ticket ID (`TKT-1042`) or confirm a daily task. | Cycle transitions to `COMPLETED`; `Task_Cycles`, `Audit_Log`, `Employee_Dashboard`, and `Manager_Dashboard` update automatically; next `FIXED_SCHEDULE` cycle is prepared. |
| **4. Daily WhatsApp Evidence & Review** | Set daily mode to `EVIDENCE_REQUIRED` (**`AlloOps > Admin & Setup > Set Daily Mode: EVIDENCE_REQUIRED`**), upload a screenshot in **Employee Action Sidebar**, then approve or reject in **Manager Review Sidebar**. | Upload stores file in the submission copy's Drive folder and sets `EVIDENCE_SUBMITTED`; **Reject** returns it with notes (`EVIDENCE_REJECTED`); **Approve** sets `EVIDENCE_VERIFIED`. |
| **5. Overdue Policy (`REQUIRE_EVIDENCE_ON_OVERDUE`)** | Run **`AlloOps > Demo & Testing > Seed Demo Scenario`**, advance time past `17:00` IST (`Simulate +65 Min`), and inspect an overdue task in **Employee Action Sidebar**. | With `TRUE` (default), overdue `SELF_CONFIRMATION` requires screenshot + code, and overdue `TICKET_ID` requires **both** Ticket ID + screenshot + code. |
| **6. Same-Day Manager Alert & Ack** | After seeding an overdue demo cycle, open **`AlloOps > Open Manager Review Sidebar`** and **Acknowledge** with comments. | `Notification_Log` records `MANAGER_ALERT`; Manager Ack records `ACKNOWLEDGED` while preserving `OVERDUE` status until the employee completes it. |
| **7. Leadership Escalation (60m Ack & 11:00 AM Resolution)** | Run **`AlloOps > Demo & Testing > Simulate +65 Min (Trigger Escalation)`** (or advance `DEMO_SIMULATED_NOW` past `11:00` AM next working day and run **`Run SLA Monitor Now`**). | `Notification_Log` records `LEADERSHIP_ESCALATION`; `Leadership_Escalated = TRUE`; repeat runs create **0** duplicates. |
| **8. Action Windows & 4-Section Dashboards** | Inspect `Employee_Dashboard` and `Manager_Dashboard`. | Both show 4 distinct sections: (1) Overdue, (2) Pending / Active (Within Action Window), (3) Upcoming (`Available_From`–`Due_Date`), and (4) Completed & Submitted. |

---

## 6. Testing Dry-Run vs. Actual Email Notifications Safely
- **Dry-Run (Default)**: `DRY_RUN_MODE` is `TRUE` by default. Every alert and escalation is logged in `Notification_Log` with `Status = DRY_RUN` without sending real emails.
- **Actual Email Delivery**:
  1. In the **Evaluator Setup Wizard**, confirm all Manager and Leadership email addresses belong to test accounts you control.
  2. Check **Disable DRY_RUN_MODE and send actual Gmail notifications** AND check the explicit confirmation box.
  3. Click **Initialize Evaluation Environment**, then trigger a demo overdue alert or escalation.
  4. Verify `Notification_Log` shows `Status = SENT` and check the recipient inbox.

---

## 7. Google Sheets Editor Permission Limitations
- Google Sheets protections, hidden/system tabs, and `onEdit` validation reverts deter accidental or unauthorized edits in normal operation.
- However, by design of Google Sheets and Google Apps Script, any user granted **Editor** access to a shared spreadsheet can technically view raw sheet tabs or open **Extensions > Apps Script**. True row-level confidentiality requires separate per-user interfaces or a backend database outside a shared spreadsheet.

---

## 8. Troubleshooting
- **Menu doesn't show `Open Evaluator Setup Wizard`**: Ensure you are viewing the explicitly designated **Submission Copy** (where `enableSubmissionEvaluatorMode()` was run by the copy owner), not the original production spreadsheet. Reload the browser tab and wait 5–10 seconds for `onOpen()` to finish.
- **"Authentication required: Google Apps Script could not identify your Google account email"**: Google Apps Script could not read your session email even after explicit invocation. Sign out of conflicting multiple Google accounts in the same browser profile, or open this submission spreadsheet in an **Incognito window** signed into a single Google account, authorize when prompted, and re-open **`AlloOps > Open Evaluator Setup Wizard`**.
- **Consumer `@gmail.com` session email is blank in `onEdit` simple triggers**: For sidebar actions (`Employee Action Sidebar`, `Manager Review Sidebar`, `Evaluator Setup Wizard`), Google Apps Script provides the authenticated user's email when authorized. If testing `onEdit` triggers from a consumer Gmail account where Google suppresses `Session.getActiveUser().getEmail()`, see `ALLOW_UNAUTHENTICATED_EDIT_FALLBACK` in `Configuration` (keep `FALSE` in production).
- **Interrupted Live Test Batch**: Run **`AlloOps > Demo & Testing > Recover Interrupted Test State`** to clean up any temporary `LTEST-*` rows and restore `Configuration`.
