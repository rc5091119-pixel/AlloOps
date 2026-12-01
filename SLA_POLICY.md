# SLA & Escalation Policy — AlloOps

All times operate in **Asia/Kolkata (IST)** and respect configured `WORKING_DAYS` and `HOLIDAYS` (`WORKING_DAILY` skips weekends/holidays; `INTERVAL_DAYS` schedules calendar intervals of `Recurrence_Days`).

## Timeline
1. **Action Window (`Available_From`)**:
   - `WORKING_DAILY`: Actionable on its assigned working day (`Due_Date`, `00:00` IST).
   - `INTERVAL_DAYS`: Defaults to `Recurrence_Days` before `Due_Date` (e.g., 7-day due Dec 22 → Dec 15; 15-day due Dec 31 → Dec 16; 30-day due Dec 31 → Dec 1), or a shorter explicit `Action_Window_Days`. Adjacent cycles never overlap: when `Available_From` equals the previous cycle's boundary date, the next cycle becomes actionable strictly after the previous cycle's `Due_Timestamp` (e.g., `17:00:01` IST).
2. **Optional Employee Reminder (`16:00` IST)**: Sent once per `PENDING` cycle due today if `EMPLOYEE_REMINDER_TIME` is configured.
3. **Task Deadline (`17:00` IST)**: Configurable per task (`Task_Master.Deadline_Time`) or globally (`TASK_DEADLINE_TIME`).
4. **Same-Day Manager Alert & Overdue Evidence Policy**:
   - On the first 15-minute `runSLAMonitor()` execution after `Due_Timestamp`, open `PENDING` cycles transition to `OVERDUE` and send a single Manager Alert email.
   - When `REQUIRE_EVIDENCE_ON_OVERDUE = TRUE` (default): overdue `SELF_CONFIRMATION` tasks require screenshot evidence with verification code, and overdue `TICKET_ID` tasks require **both** a valid Ticket ID and screenshot evidence with verification code. When `FALSE`, original proof requirements remain active.
5. **Manager Acknowledgement Window (`60` minutes)**: Measured from `Manager_Alert_Sent_At`. If the manager does not acknowledge within 60 minutes (or `DEMO_ACCEL_ACK_MINUTES` in Demo Mode), the cycle escalates to `LEADERSHIP_EMAILS` (`MANAGER_ACK_SLA_EXCEEDED`).
6. **Resolution Deadline (`11:00` IST Next Working Day)**: Even if the manager acknowledged the alert, if the cycle remains unresolved (`OVERDUE`, `EVIDENCE_REJECTED`, or `EVIDENCE_SUBMITTED` awaiting manager approval) past `11:00` AM on the next configured working day, it escalates to `LEADERSHIP_EMAILS` (`RESOLUTION_SLA_EXCEEDED` or `EVIDENCE_REVIEW_SLA_EXCEEDED`, without falsely blaming employees who already submitted evidence).

## Duplicate & Quota Safeguards
- Completed (`COMPLETED`, `EVIDENCE_VERIFIED`) cycles never trigger reminders, alerts, or escalations.
- Pre-send `ScriptProperties` markers (`SENT_<Event>_<Cycle_ID>`), `Task_Cycles` flags, and `Notification_Log` history prevent duplicate emails, including when `appendNotificationLog()` fails after a confirmed `MailApp.sendEmail()` transmission.
- `MailApp.getRemainingDailyQuota()` is checked before sending, and transient `MailApp.sendEmail()` errors retry up to `MAX_EMAIL_RETRIES` (default 3).
- All SLA processing runs independently of any `Employee_Dashboard` filter.
