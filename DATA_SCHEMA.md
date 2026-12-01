# Data Schema — AlloOps

## 1. `Task_Master`
`Task_ID`, `Task_Name`, `Assigned_To`, `Employee_Email`, `Recurrence_Type` (`WORKING_DAILY` | `INTERVAL_DAYS`), `Recurrence_Days`, `Recurrence_Mode` (`FIXED_SCHEDULE` | `COMPLETION_BASED`), `Proof_Type` (`TICKET_ID` | `SELF_CONFIRMATION` | `EVIDENCE_REQUIRED`), `Ticket_Regex`, `Deadline_Time` (`HH:MM`), `Active` (`TRUE`/`FALSE`), `Notes`, `Created_At`, `Updated_At`.

## 2. `Task_Cycles`
`Cycle_ID` (deterministic: `[DEMO-]<Task_ID>-<YYYY-MM-DD>`), `Task_ID`, `Task_Name`, `Assigned_To`, `Employee_Email`, `Period_Key`, `Due_Date`, `Due_Timestamp`, `Status` (`PENDING` | `OVERDUE` | `COMPLETED` | `EVIDENCE_SUBMITTED` | `EVIDENCE_VERIFIED` | `EVIDENCE_REJECTED`), `Proof_Type`, `Verification_Code` (`AO-XXXXXX`), `Ticket_ID`, `Completion_Method`, `Completed_At`, `Completed_By`, `Evidence_File_ID`, `Evidence_URL`, `Evidence_Review_Status`, `Evidence_Reviewed_By`, `Evidence_Reviewed_At`, `Evidence_Review_Notes`, `Manager_Alert_Sent`, `Manager_Alert_Sent_At`, `Manager_Ack_Status` (`NONE` | `ACKNOWLEDGED`), `Manager_Ack_By`, `Manager_Ack_At`, `Manager_Comments`, `Corrective_Action`, `Leadership_Escalated`, `Leadership_Escalated_At`, `Escalation_Reason`, `Is_Demo`, `Created_At`, `Updated_At`.

## 3. `Employee_Dashboard`
Operating view filtered by cell `B2` (`ALL` or employee name). Shows pending/overdue/rejected tasks (with inline `Enter_Ticket_ID` in Col H and `Confirm_Daily` checkbox in Col I) plus the last 20 completed/submitted cycles.

## 4. `Manager_Dashboard`
Centralized view showing KPIs (Total, Pending, Overdue/Rejected, Completed/Verified, Evidence Pending Review, Leadership Escalated), Employee-Wise summary, Overdue & Evidence Review Queue, and Upcoming Deadlines.

## 5. `Notification_Log`
`Log_ID`, `Timestamp`, `Event_Type`, `Cycle_ID`, `Recipient`, `Subject`, `Status` (`SENT` | `DRY_RUN` | `FAILED` | `SKIPPED_DUPLICATE`), `Error_Message`, `Attempt_Count`, `Is_Demo`.

## 6. `Audit_Log`
`Audit_ID`, `Timestamp`, `Actor`, `Action`, `Target_Type`, `Target_ID`, `Details`, `Is_Demo`.

## 7. `Configuration`
Key-value settings (`TIMEZONE`, `WORKING_DAYS`, `HOLIDAYS`, `TASK_DEADLINE_TIME`, `EMPLOYEE_REMINDER_TIME`, `MANAGER_ACK_SLA_MINUTES`, `RESOLUTION_DEADLINE_TIME`, `MANAGER_EMAIL`, `LEADERSHIP_EMAILS`, `DAILY_COMPLETION_METHOD`, `EVIDENCE_FOLDER_ID`, `DRY_RUN_MODE`, `DEMO_MODE`, `DEMO_SIMULATED_NOW`, `DEMO_ACCEL_ACK_MINUTES`, `DEFAULT_TICKET_REGEX`, `MAX_EMAIL_RETRIES`).
