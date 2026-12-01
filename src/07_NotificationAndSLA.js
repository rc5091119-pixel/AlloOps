/**
 * AlloOps — SLA Monitoring, Automated Email Alerts, & Leadership Escalation
 */

/**
 * Checks whether a notification of eventType for cycleId was already logged.
 * In real mode (isDryRun=false), DRY_RUN logs never suppress real email delivery.
 */
function hasNotificationBeenLogged_(notifLogs, eventType, cycleId, isDryRun) {
  for (var i = 0; i < notifLogs.length; i++) {
    var l = notifLogs[i];
    if (String(l.Event_Type) === eventType && String(l.Cycle_ID) === String(cycleId)) {
      if (l.Status === NOTIFICATION_STATUS.SENT) return true;
      if (isDryRun && l.Status === NOTIFICATION_STATUS.DRY_RUN) return true;
    }
  }
  return false;
}

function getLoggedNotificationTimestamp_(notifLogs, eventType, cycleId, statusFilter) {
  for (var i = notifLogs.length - 1; i >= 0; i--) {
    var l = notifLogs[i];
    if (
      String(l.Event_Type) === eventType &&
      String(l.Cycle_ID) === String(cycleId) &&
      (!statusFilter || l.Status === statusFilter)
    ) {
      return l.Timestamp || '';
    }
  }
  return '';
}

/**
 * Sends an email with controlled retries, quota check, and Dry-Run support.
 */
function sendEmailWithRetry_(ss, eventType, cycle, recipients, subject, body, config) {
  var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
  var isDryRun = String(config.DRY_RUN_MODE).toUpperCase() === 'TRUE';
  var recipientStr = recipients.join(', ');

  if (isDryRun) {
    appendNotificationLog(ss, {
      Event_Type: eventType,
      Cycle_ID: cycle.Cycle_ID,
      Recipient: recipientStr || '(none)',
      Subject: subject,
      Status: NOTIFICATION_STATUS.DRY_RUN,
      Error_Message: 'DRY_RUN_MODE=TRUE (email logged, not transmitted)',
      Attempt_Count: 1,
      Is_Demo: isDemo
    }, config);
    return { ok: true, status: NOTIFICATION_STATUS.DRY_RUN };
  }

  if (!recipients || recipients.length === 0) {
    appendNotificationLog(ss, {
      Event_Type: eventType,
      Cycle_ID: cycle.Cycle_ID,
      Recipient: '',
      Subject: subject,
      Status: NOTIFICATION_STATUS.FAILED,
      Error_Message: 'No valid recipient email addresses configured.',
      Attempt_Count: 0,
      Is_Demo: isDemo
    }, config);
    return { ok: false, status: NOTIFICATION_STATUS.FAILED, error: 'No valid recipients' };
  }

  if (typeof MailApp === 'undefined') {
    appendNotificationLog(ss, {
      Event_Type: eventType,
      Cycle_ID: cycle.Cycle_ID,
      Recipient: recipientStr,
      Subject: subject,
      Status: NOTIFICATION_STATUS.FAILED,
      Error_Message: 'MailApp service is unavailable.',
      Attempt_Count: 0,
      Is_Demo: isDemo
    }, config);
    return { ok: false, status: NOTIFICATION_STATUS.FAILED, error: 'MailApp unavailable' };
  }

  try {
    if (MailApp.getRemainingDailyQuota && MailApp.getRemainingDailyQuota() <= 0) {
      appendNotificationLog(ss, {
        Event_Type: eventType,
        Cycle_ID: cycle.Cycle_ID,
        Recipient: recipientStr,
        Subject: subject,
        Status: NOTIFICATION_STATUS.FAILED,
        Error_Message: 'MailApp daily quota exhausted.',
        Attempt_Count: 0,
        Is_Demo: isDemo
      }, config);
      return { ok: false, status: NOTIFICATION_STATUS.FAILED, error: 'Quota exhausted' };
    }
  } catch (qErr) {
    // Ignore quota check error if mock doesn't implement it
  }

  var propKey = 'SENT_' + eventType + '_' + cycle.Cycle_ID;
  var prevSentAt = getScriptProp_(propKey);
  if (prevSentAt) {
    appendNotificationLog(ss, {
      Event_Type: eventType,
      Cycle_ID: cycle.Cycle_ID,
      Recipient: recipientStr,
      Subject: subject,
      Status: NOTIFICATION_STATUS.SKIPPED_DUPLICATE,
      Error_Message: 'Recovered from prior transmission marker (' + prevSentAt + '); resend prevented.',
      Attempt_Count: 0,
      Is_Demo: isDemo
    }, config);
    return { ok: true, status: NOTIFICATION_STATUS.SENT, recoveredFromProp: true, sentAt: prevSentAt };
  }

  var maxRetries = parseInt(config.MAX_EMAIL_RETRIES, 10);
  if (isNaN(maxRetries) || maxRetries < 1) maxRetries = 3;

  var lastError = '';
  var transmitted = false;
  var sentAtStr = '';
  var usedAttempt = 0;

  // Step 1: Transmission retry loop (never retries once MailApp.sendEmail succeeds)
  for (var attempt = 1; attempt <= maxRetries; attempt++) {
    var existingMarker = getScriptProp_(propKey);
    if (existingMarker) {
      transmitted = true;
      sentAtStr = existingMarker;
      usedAttempt = attempt - 1;
      break;
    }
    try {
      MailApp.sendEmail({
        to: recipientStr,
        subject: subject,
        body: body
      });
      // Record durable transmission marker immediately after MailApp.sendEmail returns
      sentAtStr = formatTimestampIST(getNow(config));
      setScriptProp_(propKey, sentAtStr);
      transmitted = true;
      usedAttempt = attempt;
      break;
    } catch (err) {
      lastError = err && err.message ? err.message : String(err);
    }
  }

  if (transmitted) {
    // Step 2: Post-transmission persistence (failure here must NEVER trigger a resend)
    try {
      appendNotificationLog(ss, {
        Event_Type: eventType,
        Cycle_ID: cycle.Cycle_ID,
        Recipient: recipientStr,
        Subject: subject,
        Status: NOTIFICATION_STATUS.SENT,
        Error_Message: '',
        Attempt_Count: usedAttempt,
        Is_Demo: isDemo
      }, config);
      return { ok: true, status: NOTIFICATION_STATUS.SENT, sentAt: sentAtStr };
    } catch (logErr) {
      var logErrMsg = logErr && logErr.message ? logErr.message : String(logErr);
      setScriptProp_('PENDING_LOG_' + eventType + '_' + cycle.Cycle_ID, JSON.stringify({
        Event_Type: eventType,
        Cycle_ID: cycle.Cycle_ID,
        Recipient: recipientStr,
        Subject: subject,
        Status: NOTIFICATION_STATUS.SENT,
        Error_Message: 'Recovered after post-send Notification_Log write failure: ' + logErrMsg,
        Attempt_Count: usedAttempt,
        Is_Demo: isDemo,
        Timestamp: sentAtStr
      }));
      return { ok: true, status: NOTIFICATION_STATUS.SENT, sentAt: sentAtStr, logError: logErrMsg };
    }
  }

  try {
    appendNotificationLog(ss, {
      Event_Type: eventType,
      Cycle_ID: cycle.Cycle_ID,
      Recipient: recipientStr,
      Subject: subject,
      Status: NOTIFICATION_STATUS.FAILED,
      Error_Message: lastError,
      Attempt_Count: maxRetries,
      Is_Demo: isDemo
    }, config);
  } catch (failLogErr) {}

  return { ok: false, status: NOTIFICATION_STATUS.FAILED, error: lastError };
}

/**
 * Safely recovers any pending Notification_Log rows whose transmission succeeded
 * earlier but whose sheet append threw an error.
 */
function recoverPendingNotificationLogs_(ss, eventType, cycleId, config) {
  var pendingKey = 'PENDING_LOG_' + eventType + '_' + cycleId;
  var raw = getScriptProp_(pendingKey);
  if (!raw) return false;
  try {
    var payload = JSON.parse(raw);
    appendNotificationLog(ss, payload, config);
    setScriptProp_(pendingKey, '');
    return true;
  } catch (e) {
    return false;
  }
}

function getSpreadsheetUrlSafe_(ss) {
  try {
    if (ss && ss.getUrl) return ss.getUrl();
  } catch (e) {}
  return '(Open AlloOps Google Spreadsheet)';
}

function buildManagerAlertBody_(cycle, ssUrl) {
  return [
    'AlloOps — Overdue Task Alert',
    '',
    'An assigned recurring task has missed its deadline and requires your review:',
    '',
    'Employee: ' + cycle.Assigned_To + ' (' + cycle.Employee_Email + ')',
    'Task Name: ' + cycle.Task_Name,
    'Cycle ID: ' + cycle.Cycle_ID,
    'Deadline (IST): ' + cycle.Due_Timestamp,
    'Current Status: ' + cycle.Status,
    'Required Proof: ' + cycle.Proof_Type,
    '',
    'Action Required:',
    '1. Review and acknowledge this item in the Manager_Dashboard (or AlloOps > Manager Review Sidebar).',
    '2. Follow up with the employee to complete the task before the resolution SLA.',
    '',
    'Dashboard Link: ' + ssUrl
  ].join('\n');
}

function buildLeadershipEscalationBody_(cycle, reason, ssUrl) {
  var isSubmitted = String(cycle.Status || '') === CYCLE_STATUS.EVIDENCE_SUBMITTED;
  var intro = isSubmitted
    ? 'Evidence has been submitted by the employee and is awaiting Manager verification/approval past the SLA:'
    : 'An overdue operational task has breached its SLA and is escalated to leadership:';
  var lines = [
    'AlloOps — LEADERSHIP ESCALATION',
    '',
    intro,
    '',
    'Escalation Reason: ' + reason,
    'Employee: ' + cycle.Assigned_To + ' (' + cycle.Employee_Email + ')',
    'Task Name: ' + cycle.Task_Name,
    'Cycle ID: ' + cycle.Cycle_ID,
    'Original Deadline (IST): ' + cycle.Due_Timestamp,
    'Current Status: ' + cycle.Status
  ];
  if (isSubmitted) {
    lines.push('Evidence Submitted At: ' + (cycle.Completed_At || 'N/A'));
    lines.push('Evidence URL: ' + (cycle.Evidence_URL || 'N/A'));
  }
  lines.push('Manager Alert Sent At: ' + (cycle.Manager_Alert_Sent_At || 'N/A'));
  lines.push('Manager Acknowledgement: ' + (cycle.Manager_Ack_Status || ACK_STATUS.NONE));
  lines.push('Manager Comments: ' + (cycle.Manager_Comments || 'None'));
  lines.push('');
  lines.push('Dashboard Link: ' + ssUrl);
  return lines.join('\n');
}

/**
 * Computes the resolution deadline Date (next working day at RESOLUTION_DEADLINE_TIME IST).
 */
function getResolutionDeadlineDate(dueDateStr, config) {
  var nextWorkDay = getNextWorkingDay(normalizeDateString(dueDateStr), config);
  var resTime = normalizeTimeString(config.RESOLUTION_DEADLINE_TIME, '11:00');
  return parseDateTimeIST(nextWorkDay, resTime);
}

/**
 * Main time-driven monitoring job:
 * 1. Generates any newly due recurring cycles.
 * 2. Sends optional 4:00 PM employee reminders for due-today pending tasks.
 * 3. Marks missed-deadline cycles OVERDUE and sends same-day Manager Alerts.
 * 4. Checks Manager Ack SLA and Resolution SLA for Leadership Escalations.
 * 5. Refreshes dashboards.
 */
function runSLAMonitor(ssOverride) {
  return withScriptLock(function () {
    return runSLAMonitorInternal_(getSpreadsheet(ssOverride));
  });
}

function runSLAMonitorInternal_(ss, options) {
  var opts = options || {};
  var config = loadConfig(ss);
  var isDemo = String(config.DEMO_MODE).toUpperCase() === 'TRUE';
  var isDryRun = String(config.DRY_RUN_MODE).toUpperCase() === 'TRUE';
  var now = getNow(config);
  var nowMs = now.getTime();
  var nowStr = formatTimestampIST(now);
  var todayStr = formatDateIST(now);
  var ssUrl = getSpreadsheetUrlSafe_(ss);

  // Ensure cycles are up-to-date first (reuses held lock)
  generateCyclesForAllTasksInternal_(ss, { isDemo: isDemo, taskIdFilter: opts.taskIdFilter || null });

  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var nlSheet = ss.getSheetByName(SHEETS.NOTIFICATION_LOG);
  var cycles = readSheetObjects(tcSheet).filter(function (c) {
    if ((String(c.Is_Demo).toUpperCase() === 'TRUE') !== isDemo) return false;
    if (opts.taskIdFilter && String(c.Task_ID || '').trim() !== String(opts.taskIdFilter).trim()) return false;
    return true;
  });
  var notifLogs = readSheetObjects(nlSheet);

  var ackMinutes = isDemo
    ? (parseInt(config.DEMO_ACCEL_ACK_MINUTES, 10) || 2)
    : (parseInt(config.MANAGER_ACK_SLA_MINUTES, 10) || 60);
  var ackWindowMs = ackMinutes * 60 * 1000;

  var managerRecipients = parseEmailList(config.MANAGER_EMAIL);
  var leadershipRecipients = parseEmailList(config.LEADERSHIP_EMAILS);

  var summary = {
    checked: cycles.length,
    markedOverdue: 0,
    remindersSent: 0,
    managerAlertsSent: 0,
    escalationsSent: 0,
    dryRun: isDryRun,
    errors: []
  };

  cycles.forEach(function (cycle) {
    // Only COMPLETED and EVIDENCE_VERIFIED are terminal; EVIDENCE_SUBMITTED remains subject to review/resolution SLA!
    if (cycle.Status === CYCLE_STATUS.COMPLETED || cycle.Status === CYCLE_STATUS.EVIDENCE_VERIFIED) {
      return;
    }

    // Recover any pending notification log entries for this cycle before checking duplicates
    [NOTIFICATION_EVENT.EMPLOYEE_REMINDER, NOTIFICATION_EVENT.MANAGER_ALERT, NOTIFICATION_EVENT.LEADERSHIP_ESCALATION].forEach(function (evt) {
      if (recoverPendingNotificationLogs_(ss, evt, cycle.Cycle_ID, config)) {
        notifLogs = readSheetObjects(nlSheet);
      }
    });

    var dueDt = new Date(cycle.Due_Timestamp);
    if (isNaN(dueDt.getTime())) return;
    var dueMs = dueDt.getTime();
    var dirty = false;
    var isAwaitingEvidenceReview = (cycle.Status === CYCLE_STATUS.EVIDENCE_SUBMITTED);

    // A. Optional employee reminder (e.g. 16:00 on Due_Date, before deadline)
    if (!isAwaitingEvidenceReview && cycle.Status === CYCLE_STATUS.PENDING && nowMs < dueMs && normalizeDateString(cycle.Due_Date) === todayStr) {
      var reminderTime = String(config.EMPLOYEE_REMINDER_TIME || '').trim();
      if (reminderTime) {
        var remDt = parseDateTimeIST(todayStr, reminderTime);
        if (nowMs >= remDt.getTime() && !hasNotificationBeenLogged_(notifLogs, NOTIFICATION_EVENT.EMPLOYEE_REMINDER, cycle.Cycle_ID, isDryRun)) {
          var empRec = parseEmailList(cycle.Employee_Email);
          var remRes = sendEmailWithRetry_(
            ss,
            NOTIFICATION_EVENT.EMPLOYEE_REMINDER,
            cycle,
            empRec,
            '[AlloOps Reminder] Task Due Today at ' + (config.TASK_DEADLINE_TIME || '17:00') + ': ' + cycle.Task_Name,
            'Hi ' + cycle.Assigned_To + ',\n\nReminder: "' + cycle.Task_Name + '" (Cycle: ' + cycle.Cycle_ID + ') is due today at ' + cycle.Due_Timestamp + '.\n\nDashboard: ' + ssUrl,
            config
          );
          if (remRes.ok) {
            summary.remindersSent++;
            notifLogs.push({ Event_Type: NOTIFICATION_EVENT.EMPLOYEE_REMINDER, Cycle_ID: cycle.Cycle_ID, Status: remRes.status, Timestamp: nowStr });
          }
        }
      }
    }

    // B. Missed deadline -> OVERDUE + Overdue Evidence Policy + Manager Alert
    if (nowMs > dueMs) {
      if (!isAwaitingEvidenceReview && cycle.Status === CYCLE_STATUS.PENDING) {
        cycle.Status = CYCLE_STATUS.OVERDUE;
        cycle.Updated_At = nowStr;
        dirty = true;
        summary.markedOverdue++;
        appendAuditLog(ss, 'SYSTEM_SLA', 'MARKED_OVERDUE', 'CYCLE', cycle.Cycle_ID, { dueTimestamp: cycle.Due_Timestamp }, isDemo, config);
      }

      if (!isAwaitingEvidenceReview && typeof upgradeCycleToOverdueEvidenceIfNeeded_ === 'function') {
        if (upgradeCycleToOverdueEvidenceIfNeeded_(ss, tcSheet, cycle, config, 'SYSTEM_SLA', now, true)) {
          dirty = true;
        }
      }

      var realAlertSent = String(cycle.Manager_Alert_Sent).toUpperCase() === 'TRUE' ||
        hasNotificationBeenLogged_(notifLogs, NOTIFICATION_EVENT.MANAGER_ALERT, cycle.Cycle_ID, false);
      var alertAlreadyHandled = isDryRun
        ? hasNotificationBeenLogged_(notifLogs, NOTIFICATION_EVENT.MANAGER_ALERT, cycle.Cycle_ID, true)
        : realAlertSent;

      if (!isAwaitingEvidenceReview && !alertAlreadyHandled) {
        var alertRes = sendEmailWithRetry_(
          ss,
          NOTIFICATION_EVENT.MANAGER_ALERT,
          cycle,
          managerRecipients,
          '[AlloOps Alert] Overdue Task: ' + cycle.Task_Name + ' (' + cycle.Assigned_To + ')',
          buildManagerAlertBody_(cycle, ssUrl),
          config
        );
        if (alertRes.ok) {
          summary.managerAlertsSent++;
          notifLogs.push({ Event_Type: NOTIFICATION_EVENT.MANAGER_ALERT, Cycle_ID: cycle.Cycle_ID, Status: alertRes.status, Timestamp: nowStr });
          if (alertRes.status === NOTIFICATION_STATUS.SENT) {
            cycle.Manager_Alert_Sent = 'TRUE';
            cycle.Manager_Alert_Sent_At = alertRes.sentAt || nowStr;
            cycle.Updated_At = nowStr;
            dirty = true;
          }
          appendAuditLog(ss, 'SYSTEM_SLA', 'MANAGER_ALERT_SENT', 'CYCLE', cycle.Cycle_ID, { status: alertRes.status }, isDemo, config);
        } else {
          summary.errors.push('Manager alert failed for ' + cycle.Cycle_ID + ': ' + alertRes.error);
        }
      }

      // C. Leadership Escalation check
      var realEscalated = String(cycle.Leadership_Escalated).toUpperCase() === 'TRUE' ||
        hasNotificationBeenLogged_(notifLogs, NOTIFICATION_EVENT.LEADERSHIP_ESCALATION, cycle.Cycle_ID, false);
      var alreadyEscalated = isDryRun
        ? hasNotificationBeenLogged_(notifLogs, NOTIFICATION_EVENT.LEADERSHIP_ESCALATION, cycle.Cycle_ID, true)
        : realEscalated;

      var effectiveAlertSentAt = cycle.Manager_Alert_Sent_At ||
        (isDryRun ? getLoggedNotificationTimestamp_(notifLogs, NOTIFICATION_EVENT.MANAGER_ALERT, cycle.Cycle_ID, NOTIFICATION_STATUS.DRY_RUN) : '');
      var hasEffectiveAlert = (String(cycle.Manager_Alert_Sent).toUpperCase() === 'TRUE') ||
        (isDryRun && !!effectiveAlertSentAt);

      if (!alreadyEscalated && (hasEffectiveAlert || isAwaitingEvidenceReview)) {
        var escalationReason = '';

        // 1. Check Manager Acknowledgement SLA (when manager alert was sent)
        if (hasEffectiveAlert && cycle.Manager_Ack_Status !== ACK_STATUS.ACKNOWLEDGED && effectiveAlertSentAt) {
          var alertDt = new Date(effectiveAlertSentAt);
          if (!isNaN(alertDt.getTime()) && (nowMs - alertDt.getTime()) >= ackWindowMs) {
            escalationReason = isAwaitingEvidenceReview
              ? ('EVIDENCE_REVIEW_ACK_SLA_EXCEEDED (' + ackMinutes + ' min without manager acknowledgement/review)')
              : ('MANAGER_ACK_SLA_EXCEEDED (' + ackMinutes + ' min without acknowledgement)');
          }
        }

        // 2. Check Resolution Deadline SLA (11:00 AM next working day)
        if (!escalationReason) {
          var resDeadline = getResolutionDeadlineDate(cycle.Due_Date, config);
          if (nowMs >= resDeadline.getTime()) {
            escalationReason = isAwaitingEvidenceReview
              ? ('EVIDENCE_REVIEW_SLA_EXCEEDED (evidence submitted and awaiting Manager approval past ' + formatTimestampIST(resDeadline) + ')')
              : ('RESOLUTION_SLA_EXCEEDED (unresolved past ' + formatTimestampIST(resDeadline) + ')');
          }
        }

        if (escalationReason) {
          var escRes = sendEmailWithRetry_(
            ss,
            NOTIFICATION_EVENT.LEADERSHIP_ESCALATION,
            cycle,
            leadershipRecipients,
            '[AlloOps ESCALATION] Unresolved Task: ' + cycle.Task_Name + ' (' + cycle.Assigned_To + ')',
            buildLeadershipEscalationBody_(cycle, escalationReason, ssUrl),
            config
          );
          if (escRes.ok) {
            summary.escalationsSent++;
            notifLogs.push({ Event_Type: NOTIFICATION_EVENT.LEADERSHIP_ESCALATION, Cycle_ID: cycle.Cycle_ID, Status: escRes.status, Timestamp: nowStr });
            if (escRes.status === NOTIFICATION_STATUS.SENT) {
              cycle.Leadership_Escalated = 'TRUE';
              cycle.Leadership_Escalated_At = escRes.sentAt || nowStr;
              cycle.Escalation_Reason = escalationReason;
              cycle.Updated_At = nowStr;
              dirty = true;
            }
            appendAuditLog(ss, 'SYSTEM_SLA', 'LEADERSHIP_ESCALATED', 'CYCLE', cycle.Cycle_ID, { reason: escalationReason, status: escRes.status }, isDemo, config);
          } else {
            summary.errors.push('Leadership escalation failed for ' + cycle.Cycle_ID + ': ' + escRes.error);
          }
        }
      }
    }

    if (dirty) {
      writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);
    }
  });

  if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
  if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return summary;
}

if (typeof module !== 'undefined') {
  module.exports = {
    runSLAMonitor: runSLAMonitor,
    runSLAMonitorInternal_: runSLAMonitorInternal_,
    getResolutionDeadlineDate: getResolutionDeadlineDate,
    sendEmailWithRetry_: sendEmailWithRetry_,
    hasNotificationBeenLogged_: hasNotificationBeenLogged_
  };
}
