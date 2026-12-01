# User Guide — AlloOps

## For Employees
1. Open **`AlloOps > Open Employee Action Sidebar`** (your independent, email-locked operating view).
   - *Note*: `Employee_Dashboard!B2` is a shared Manager-controlled filter. Do not edit `B2` on the sheet; use the **Employee Action Sidebar** for your personal task list.
2. Tasks in the sidebar are grouped into:
   - **Overdue & Rejected**: Tasks past deadline or rejected by Manager (with rejection notes and verification code).
   - **Pending / Active**: Tasks within their active `Available_From`–`Due_Date` window.
   - **Awaiting Manager Review**: Submitted evidence (`EVIDENCE_SUBMITTED`), shown read-only until Manager approval.
   - **Upcoming**: Future scheduled cycles (non-actionable until `Available_From`).
3. Complete a task in **one place** (Sidebar or authorized `Employee_Dashboard` row):
   - **Portal Tasks (`TICKET_ID`)**: Enter a valid Ticket ID (if overdue with `REQUIRE_EVIDENCE_ON_OVERDUE=TRUE`, submit **both** Ticket ID and screenshot evidence with the displayed verification code in the sidebar).
   - **Daily Update (`SELF_CONFIRMATION`)**: Confirm in the sidebar or check Column I on `Employee_Dashboard` (if overdue with `REQUIRE_EVIDENCE_ON_OVERDUE=TRUE`, upload screenshot evidence with verification code in the sidebar).
   - **Daily Update (`EVIDENCE_REQUIRED`)**: Include the unique verification code (`AO-XXXXXX`) in your WhatsApp message, take a screenshot, and upload it in the sidebar.

## For Managers
1. Use **`Employee_Dashboard!B2`** to inspect the shared sheet view by employee (`ALL` or specific employee).
2. Open **`Manager_Dashboard`** for KPIs, Employee-Wise summary, and 4 sections: (1) Overdue/Escalated/Evidence Review Queue, (2) Pending/Active, (3) Upcoming + `COMPLETION_BASED` awaiting-completion notes, and (4) Completed & Submitted.
3. Open **`AlloOps > Open Manager Review Sidebar`** to:
   - **Acknowledge** an overdue task with comments and corrective action (preserves `OVERDUE` status until completed).
   - **Approve or Reject** submitted evidence (rejection requires notes and returns the task to the employee).
4. Use **`diagnoseAssignmentMismatches()`** to inspect any `Task_Master`/`Task_Cycles` email mismatches, and **`reassignCycleOwnership()`** for audited cycle reassignment if needed.
