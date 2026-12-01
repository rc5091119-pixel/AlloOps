# SLA & Escalation Policy — AlloOps

All times operate in **Asia/Kolkata (IST)** and respect configured `WORKING_DAYS` and `HOLIDAYS`.

## Timeline
1. **Optional Employee Reminder (`16:00` IST)**: Sent once per `PENDING` cycle due today if `EMPLOYEE_REMINDER_TIME` is configured.
2. **Task Deadline (`17:00` IST)**: Configurable per task (`Task_Master.Deadline_Time`) or globally (`TASK_DEADLINE_TIME`).
3. **Same-Day Manager Alert**: On the first 15-minute `runSLAMonitor()` execution after `Due_Timestamp`, open `PENDING` cycles transition to `OVERDUE` and send a single Manager Alert email containing Employee, Task, Cycle ID, Deadline, Status, and Dashboard Link.
4. **Manager Acknowledgement Window (`60` minutes)**: Measured from `Manager_Alert_Sent_At`. If the manager does not acknowledge via `Manager Review Sidebar` / `acknowledgeOverdueCycle()` within 60 minutes (or `DEMO_ACCEL_ACK_MINUTES` in Demo Mode), the cycle escalates to `LEADERSHIP_EMAILS` (`Reason: MANAGER_ACK_SLA_EXCEEDED`).
5. **Resolution Deadline (`11:00` IST Next Working Day)**: Even if the manager acknowledged the alert, if the underlying task remains open past `11:00` AM on the next configured working day, it escalates to `LEADERSHIP_EMAILS` (`Reason: RESOLUTION_SLA_EXCEEDED`).

## Duplicate & Quota Safeguards
- Completed (`COMPLETED`, `EVIDENCE_SUBMITTED`, `EVIDENCE_VERIFIED`) tasks never trigger reminders, alerts, or escalations.
- Both `Task_Cycles` boolean flags and `Notification_Log` history are checked before sending any email.
- `MailApp.getRemainingDailyQuota()` is checked before sending, and transient errors retry up to `MAX_EMAIL_RETRIES` (default 3).
