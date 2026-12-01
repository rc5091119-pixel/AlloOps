/**
 * AlloOps — Recurring Task Engine & Cycle Generator
 */

/**
 * Calculates the next due date (YYYY-MM-DD) from a reference date string.
 * Always lands on a configured working day (skips weekends and holidays).
 */
function calculateNextDueDate(task, referenceDateStr, config) {
  var recType = String(task.Recurrence_Type || RECURRENCE_TYPE.INTERVAL_DAYS).trim().toUpperCase();
  var days = parseInt(task.Recurrence_Days, 10);
  if (isNaN(days) || days < 1) days = 1;

  if (!referenceDateStr) {
    var initDue = normalizeDateString(task.Initial_Due_Date);
    if (initDue && /^\d{4}-\d{2}-\d{2}$/.test(initDue)) {
      return getSameOrNextWorkingDay(initDue, config);
    }
    var todayStr = formatDateIST(getNow(config));
    return getSameOrNextWorkingDay(todayStr, config);
  }

  if (recType === RECURRENCE_TYPE.WORKING_DAILY) {
    return getNextWorkingDay(referenceDateStr, config);
  }

  var rawNext = addDaysIST(referenceDateStr, days);
  return getSameOrNextWorkingDay(rawNext, config);
}

/**
 * Returns true if a cycle status is considered terminal/satisfied for advancing recurrence.
 */
function isCycleSatisfiedForRecurrence(status) {
  return (
    status === CYCLE_STATUS.COMPLETED ||
    status === CYCLE_STATUS.EVIDENCE_VERIFIED ||
    status === CYCLE_STATUS.EVIDENCE_SUBMITTED
  );
}

/**
 * Returns true if a cycle is still open / actionable by the employee.
 */
function isCycleOpenForEmployee(status) {
  return (
    status === CYCLE_STATUS.PENDING ||
    status === CYCLE_STATUS.OVERDUE ||
    status === CYCLE_STATUS.EVIDENCE_REJECTED
  );
}

/**
 * Builds a new cycle object with deterministic Cycle_ID and Verification_Code.
 */
function buildCycleObject(task, dueDateStr, config, isDemo) {
  var cleanDueDate = normalizeDateString(dueDateStr);
  var rawTime = (task.Deadline_Time !== undefined && task.Deadline_Time !== null && task.Deadline_Time !== '')
    ? task.Deadline_Time
    : (config.TASK_DEADLINE_TIME || '17:00');
  var deadlineTime = normalizeTimeString(rawTime, '17:00');
  var dueDt = parseDateTimeIST(cleanDueDate, deadlineTime);
  var nowStr = formatTimestampIST(getNow(config));
  var periodKey = cleanDueDate;
  var cycleId = generateDeterministicCycleId(task.Task_ID, periodKey, isDemo);
  var proofType = String(task.Proof_Type || PROOF_TYPE.TICKET_ID).trim().toUpperCase();
  var verificationCode = proofType === PROOF_TYPE.EVIDENCE_REQUIRED
    ? generateVerificationCode(cycleId)
    : '';

  return {
    Cycle_ID: cycleId,
    Task_ID: task.Task_ID,
    Task_Name: task.Task_Name,
    Assigned_To: task.Assigned_To,
    Employee_Email: task.Employee_Email,
    Period_Key: periodKey,
    Due_Date: cleanDueDate,
    Due_Timestamp: formatTimestampIST(dueDt),
    Status: CYCLE_STATUS.PENDING,
    Proof_Type: proofType,
    Verification_Code: verificationCode,
    Ticket_ID: '',
    Completion_Method: '',
    Completed_At: '',
    Completed_By: '',
    Evidence_File_ID: '',
    Evidence_URL: '',
    Evidence_Review_Status: proofType === PROOF_TYPE.EVIDENCE_REQUIRED ? EVIDENCE_REVIEW_STATUS.NONE : '',
    Evidence_Reviewed_By: '',
    Evidence_Reviewed_At: '',
    Evidence_Review_Notes: '',
    Manager_Alert_Sent: 'FALSE',
    Manager_Alert_Sent_At: '',
    Manager_Ack_Status: ACK_STATUS.NONE,
    Manager_Ack_By: '',
    Manager_Ack_At: '',
    Manager_Comments: '',
    Corrective_Action: '',
    Leadership_Escalated: 'FALSE',
    Leadership_Escalated_At: '',
    Escalation_Reason: '',
    Is_Demo: isDemo ? 'TRUE' : 'FALSE',
    Created_At: nowStr,
    Updated_At: nowStr,
    Original_Proof_Type: proofType,
    Overdue_Evidence_Required: 'FALSE'
  };
}

/**
 * Generates initial or next recurring cycles for all active tasks in Task_Master.
 * Idempotent: never creates duplicate Cycle_IDs.
 */
function generateCyclesForAllTasks(options) {
  return withScriptLock(function () {
    return generateCyclesForAllTasksInternal_(getSpreadsheet(), options);
  });
}

function generateCyclesForAllTasksInternal_(ss, options) {
  var config = loadConfig(ss);
  var opts = options || {};
  var isDemo = opts.isDemo !== undefined ? !!opts.isDemo : (String(config.DEMO_MODE).toUpperCase() === 'TRUE');
  var now = getNow(config);
  var todayStr = formatDateIST(now);

    var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
    var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
    if (!tmSheet || !tcSheet) {
      throw new Error('Required sheets missing. Run setupSystem() first.');
    }

    var tasks = readSheetObjects(tmSheet).filter(function (t) {
      return t.Active === true || String(t.Active).toUpperCase() === 'TRUE';
    });

    var allCycles = readSheetObjects(tcSheet);
    var existingById = {};
    var cyclesByTask = {};

    allCycles.forEach(function (c) {
      var cid = String(c.Cycle_ID || '').trim();
      if (cid) existingById[cid] = c;
      var cIsDemo = String(c.Is_Demo).toUpperCase() === 'TRUE';
      if (cIsDemo === isDemo) {
        if (!cyclesByTask[c.Task_ID]) cyclesByTask[c.Task_ID] = [];
        cyclesByTask[c.Task_ID].push(c);
      }
    });

    var created = [];

    tasks.forEach(function (task) {
      var taskCycles = (cyclesByTask[task.Task_ID] || []).slice().sort(function (a, b) {
        return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
      });

      var nextDueDate = null;

      if (taskCycles.length === 0) {
        // Initial cycle
        nextDueDate = calculateNextDueDate(task, null, config);
      } else {
        var latest = taskCycles[taskCycles.length - 1];
        var latestDueDate = normalizeDateString(latest.Due_Date);
        var recMode = String(task.Recurrence_Mode || RECURRENCE_MODE.FIXED_SCHEDULE).trim().toUpperCase();

        if (
          latest.Status === CYCLE_STATUS.COMPLETED ||
          latest.Status === CYCLE_STATUS.EVIDENCE_VERIFIED ||
          (recMode !== RECURRENCE_MODE.COMPLETION_BASED && latest.Status === CYCLE_STATUS.EVIDENCE_SUBMITTED)
        ) {
          if (recMode === RECURRENCE_MODE.COMPLETION_BASED) {
            var compDateStr = latest.Completed_At ? normalizeDateString(new Date(latest.Completed_At)) : todayStr;
            nextDueDate = calculateNextDueDate(task, compDateStr, config);
          } else {
            // FIXED_SCHEDULE: advance from previous Due_Date; if completed very late, step forward to >= todayStr
            var candidate = calculateNextDueDate(task, latestDueDate, config);
            var guard = 0;
            while (candidate < todayStr && guard < 100) {
              candidate = calculateNextDueDate(task, candidate, config);
              guard++;
            }
            nextDueDate = candidate;
          }
        } else {
          // Latest cycle is still open (PENDING / OVERDUE / EVIDENCE_REJECTED)
          if (recMode === RECURRENCE_MODE.FIXED_SCHEDULE) {
            var candidateOpen = calculateNextDueDate(task, latestDueDate, config);
            // Only generate next cycle if its due date has arrived (<= todayStr)
            if (candidateOpen <= todayStr) {
              nextDueDate = candidateOpen;
            }
          }
        }
      }

      if (nextDueDate) {
        var candidateId = generateDeterministicCycleId(task.Task_ID, nextDueDate, isDemo);
        if (!existingById[candidateId]) {
          var newCycle = buildCycleObject(task, nextDueDate, config, isDemo);
          appendSheetObject(tcSheet, HEADERS.TASK_CYCLES, newCycle);
          existingById[candidateId] = newCycle;
          created.push(newCycle);

          appendAuditLog(
            ss,
            'SYSTEM_RECURRENCE',
            'CYCLE_CREATED',
            'CYCLE',
            newCycle.Cycle_ID,
            { taskId: task.Task_ID, dueDate: nextDueDate, proofType: newCycle.Proof_Type },
            isDemo,
            config
          );
        }
      }
    });

  return {
    ok: true,
    createdCount: created.length,
    createdCycles: created
  };
}

/**
 * Ensures the next cycle is prepared immediately after a specific cycle is completed.
 * Assumes caller already holds the script lock.
 */
function ensureNextCycleForTask_(ss, taskId, completedCycle, config) {
  var isDemo = String(completedCycle.Is_Demo).toUpperCase() === 'TRUE';
  return generateCyclesForAllTasksInternal_(ss, { isDemo: isDemo });
}

/**
 * Safely synchronizes Assigned_To and Employee_Email from Task_Master to eligible
 * open cycles (PENDING, OVERDUE, EVIDENCE_REJECTED that are not yet Leadership_Escalated).
 * Preserves COMPLETED, EVIDENCE_VERIFIED, EVIDENCE_SUBMITTED, and already-escalated cycles.
 */
function syncEmployeeAssignments(taskIdFilter) {
  return withScriptLock(function () {
    return syncEmployeeAssignmentsInternal_(getCurrentActorEmail(), getSpreadsheet(), taskIdFilter);
  });
}

function syncEmployeeAssignmentsInternal_(actorOverride, ssOverride, taskIdFilter) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var actor = actorOverride || getCurrentActorEmail();

  // Restrict reassignment to authorized administrators (Manager / Leadership)
  if (typeof assertManagerAuthorized_ === 'function') {
    assertManagerAuthorized_(ss, taskIdFilter || 'TASK_MASTER', actor, config);
  }

    var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
    var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
    if (!tmSheet || !tcSheet) {
      throw new Error('Required sheets missing. Run setupSystem() first.');
    }

    var tasks = readSheetObjects(tmSheet);
    var taskMap = {};
    tasks.forEach(function (t) {
      if (t.Task_ID) taskMap[String(t.Task_ID).trim()] = t;
    });

    var cycles = readSheetObjects(tcSheet);
    var nowStr = formatTimestampIST(getNow(config));
    var syncedCycleIds = [];
    var skippedCycleIds = [];
    var invalidTasks = {};

    cycles.forEach(function (cycle) {
      var taskId = String(cycle.Task_ID || '').trim();
      if (taskIdFilter && taskId !== String(taskIdFilter).trim()) return;

      var task = taskMap[taskId];
      if (!task) return;

      var newName = String(task.Assigned_To || '').trim();
      var newEmail = String(task.Employee_Email || '').trim();
      var oldName = String(cycle.Assigned_To || '').trim();
      var oldEmail = String(cycle.Employee_Email || '').trim();

      if (newName === oldName && newEmail === oldEmail) {
        return;
      }

      var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';

      if (!isValidEmail(newEmail)) {
        if (!invalidTasks[taskId]) {
          invalidTasks[taskId] = true;
          appendAuditLog(
            ss,
            actor,
            'INVALID_ASSIGNMENT_EMAIL',
            'TASK',
            taskId,
            { invalidEmail: newEmail },
            isDemo,
            config
          );
        }
        return;
      }

      // Preserve completed cycles and their historical ownership
      if (cycle.Status === CYCLE_STATUS.COMPLETED || cycle.Status === CYCLE_STATUS.EVIDENCE_VERIFIED) {
        skippedCycleIds.push(cycle.Cycle_ID);
        return;
      }

      // Preserve submitted evidence mid-review
      if (cycle.Status === CYCLE_STATUS.EVIDENCE_SUBMITTED) {
        skippedCycleIds.push(cycle.Cycle_ID);
        appendAuditLog(
          ss,
          actor,
          'CYCLE_ASSIGNMENT_SKIPPED',
          'CYCLE',
          cycle.Cycle_ID,
          { reason: 'EVIDENCE_SUBMITTED_PRESERVED', oldEmail: oldEmail, requestedEmail: newEmail },
          isDemo,
          config
        );
        return;
      }

      // Preserve already-escalated cycles
      if (String(cycle.Leadership_Escalated).toUpperCase() === 'TRUE') {
        skippedCycleIds.push(cycle.Cycle_ID);
        appendAuditLog(
          ss,
          actor,
          'CYCLE_ASSIGNMENT_SKIPPED',
          'CYCLE',
          cycle.Cycle_ID,
          { reason: 'ALREADY_ESCALATED_PRESERVED', oldEmail: oldEmail, requestedEmail: newEmail },
          isDemo,
          config
        );
        return;
      }

      // Eligible open cycles: PENDING, OVERDUE, EVIDENCE_REJECTED
      if (isCycleOpenForEmployee(cycle.Status)) {
        cycle.Assigned_To = newName;
        cycle.Employee_Email = newEmail;
        cycle.Updated_At = nowStr;
        writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);
        syncedCycleIds.push(cycle.Cycle_ID);

        appendAuditLog(
          ss,
          actor,
          'CYCLE_ASSIGNMENT_SYNCED',
          'CYCLE',
          cycle.Cycle_ID,
          {
            taskId: taskId,
            cycleStatus: cycle.Status,
            oldAssignedTo: oldName,
            newAssignedTo: newName,
            oldEmail: oldEmail,
            newEmail: newEmail
          },
          isDemo,
          config
        );
      }
    });

    if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
    if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return {
    ok: true,
    syncedCount: syncedCycleIds.length,
    skippedCount: skippedCycleIds.length,
    syncedCycleIds: syncedCycleIds,
    skippedCycleIds: skippedCycleIds
  };
}

/**
 * Inspects existing Task_Cycles for Due_Timestamp mismatches (e.g. midnight 00:00 instead of 17:00 IST)
 * and optionally repairs ONLY eligible PENDING cycles (never completed, evidence, or alerted/escalated cycles).
 */
function inspectAndRepairDeadlines(applyChanges) {
  return withScriptLock(function () {
    return inspectAndRepairDeadlinesInternal_(!!applyChanges, getCurrentActorEmail(), getSpreadsheet());
  });
}

function inspectAndRepairDeadlinesInternal_(applyChanges, actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var actor = actorOverride || getCurrentActorEmail();

  if (typeof assertManagerAuthorized_ === 'function') {
    assertManagerAuthorized_(ss, 'DEADLINE_REPAIR', actor, config);
  }

  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  if (!tmSheet || !tcSheet) {
    throw new Error('Required sheets missing. Run setupSystem() first.');
  }

  var taskMap = {};
  readSheetObjects(tmSheet).forEach(function (t) {
    if (t.Task_ID) taskMap[String(t.Task_ID).trim()] = t;
  });

  var cycles = readSheetObjects(tcSheet);
  var nowStr = formatTimestampIST(getNow(config));
  var eligible = [];
  var skipped = [];
  var repairedCount = 0;

  cycles.forEach(function (c) {
    var task = taskMap[String(c.Task_ID || '').trim()] || {};
    var cleanDueDate = normalizeDateString(c.Due_Date);
    if (!cleanDueDate) return;

    var rawTime = (task.Deadline_Time !== undefined && task.Deadline_Time !== null && task.Deadline_Time !== '')
      ? task.Deadline_Time
      : (config.TASK_DEADLINE_TIME || '17:00');
    var expectedTime = normalizeTimeString(rawTime, '17:00');
    var expectedTs = formatTimestampIST(parseDateTimeIST(cleanDueDate, expectedTime));

    var currentTs = '';
    if (c.Due_Timestamp instanceof Date && !isNaN(c.Due_Timestamp.getTime())) {
      currentTs = formatTimestampIST(c.Due_Timestamp);
    } else {
      currentTs = String(c.Due_Timestamp || '').trim();
    }

    if (currentTs === expectedTs) return;

    var isAlerted = String(c.Manager_Alert_Sent).toUpperCase() === 'TRUE';
    var isEscalated = String(c.Leadership_Escalated).toUpperCase() === 'TRUE';
    var isEligible = (c.Status === CYCLE_STATUS.PENDING) && !isAlerted && !isEscalated;

    var entry = {
      cycleId: c.Cycle_ID,
      status: c.Status,
      currentDueTimestamp: currentTs,
      expectedDueTimestamp: expectedTs,
      eligible: isEligible,
      reason: isEligible ? 'ELIGIBLE_PENDING' : ('PRESERVED_' + c.Status + (isAlerted ? '_ALERTED' : '') + (isEscalated ? '_ESCALATED' : ''))
    };

    if (isEligible) {
      eligible.push(entry);
      if (applyChanges) {
        c.Due_Date = cleanDueDate;
        c.Due_Timestamp = expectedTs;
        c.Updated_At = nowStr;
        writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, c._rowIndex, c);
        repairedCount++;

        appendAuditLog(
          ss,
          actor,
          'DEADLINE_REPAIRED',
          'CYCLE',
          c.Cycle_ID,
          { oldDueTimestamp: currentTs, newDueTimestamp: expectedTs },
          String(c.Is_Demo).toUpperCase() === 'TRUE',
          config
        );
      }
    } else {
      skipped.push(entry);
    }
  });

  if (applyChanges && repairedCount > 0) {
    if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
    if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);
  }

  return {
    ok: true,
    dryRun: !applyChanges,
    totalMismatches: eligible.length + skipped.length,
    eligibleCount: eligible.length,
    skippedCount: skipped.length,
    repairedCount: repairedCount,
    eligible: eligible,
    skipped: skipped
  };
}

/**
 * Safely synchronizes Proof_Type from Task_Master to eligible PENDING cycles that have
 * no completion activity, no evidence activity, and no manager alert / escalation.
 * Preserves COMPLETED, EVIDENCE_SUBMITTED, EVIDENCE_VERIFIED, EVIDENCE_REJECTED, OVERDUE, and alerted/escalated cycles.
 */
function syncProofTypeChanges(taskIdFilter) {
  return withScriptLock(function () {
    return syncProofTypeChangesInternal_(getCurrentActorEmail(), getSpreadsheet(), taskIdFilter);
  });
}

function syncProofTypeChangesInternal_(actorOverride, ssOverride, taskIdFilter) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var actor = actorOverride || getCurrentActorEmail();

  if (typeof assertManagerAuthorized_ === 'function') {
    assertManagerAuthorized_(ss, taskIdFilter || 'TASK_MASTER', actor, config);
  }

  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  if (!tmSheet || !tcSheet) {
    throw new Error('Required sheets missing. Run setupSystem() first.');
  }

  var tasks = readSheetObjects(tmSheet);
  var taskMap = {};
  tasks.forEach(function (t) {
    if (t.Task_ID) taskMap[String(t.Task_ID).trim()] = t;
  });

  var validProofTypes = [PROOF_TYPE.TICKET_ID, PROOF_TYPE.SELF_CONFIRMATION, PROOF_TYPE.EVIDENCE_REQUIRED];
  var cycles = readSheetObjects(tcSheet);
  var nowStr = formatTimestampIST(getNow(config));
  var syncedCycleIds = [];
  var skippedCycleIds = [];

  cycles.forEach(function (cycle) {
    var taskId = String(cycle.Task_ID || '').trim();
    if (taskIdFilter && taskId !== String(taskIdFilter).trim()) return;

    var task = taskMap[taskId];
    if (!task) return;

    var newProof = String(task.Proof_Type || '').trim().toUpperCase();
    var oldProof = String(cycle.Proof_Type || '').trim().toUpperCase();
    if (!newProof || newProof === oldProof) return;

    if (validProofTypes.indexOf(newProof) === -1) {
      throw new Error('Invalid Proof_Type "' + newProof + '" on ' + taskId);
    }

    var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
    var hasCompletionActivity = !!(cycle.Completed_At || cycle.Completed_By || cycle.Ticket_ID);
    var hasEvidenceActivity = !!(
      cycle.Evidence_File_ID ||
      cycle.Evidence_URL ||
      (cycle.Evidence_Review_Status && cycle.Evidence_Review_Status !== EVIDENCE_REVIEW_STATUS.NONE)
    );
    var isAlertedOrEscalated =
      String(cycle.Manager_Alert_Sent).toUpperCase() === 'TRUE' ||
      String(cycle.Leadership_Escalated).toUpperCase() === 'TRUE';

    var isEligible =
      cycle.Status === CYCLE_STATUS.PENDING &&
      !hasCompletionActivity &&
      !hasEvidenceActivity &&
      !isAlertedOrEscalated;

    if (!isEligible) {
      skippedCycleIds.push(cycle.Cycle_ID);
      if (cycle.Status !== CYCLE_STATUS.COMPLETED && cycle.Status !== CYCLE_STATUS.EVIDENCE_VERIFIED) {
        appendAuditLog(
          ss,
          actor,
          'CYCLE_PROOF_TYPE_SKIPPED',
          'CYCLE',
          cycle.Cycle_ID,
          {
            taskId: taskId,
            status: cycle.Status,
            oldProofType: oldProof,
            requestedProofType: newProof,
            isAlertedOrEscalated: isAlertedOrEscalated
          },
          isDemo,
          config
        );
      }
      return;
    }

    cycle.Proof_Type = newProof;
    cycle.Original_Proof_Type = newProof;
    if (newProof === PROOF_TYPE.EVIDENCE_REQUIRED) {
      cycle.Verification_Code = generateVerificationCode(cycle.Cycle_ID);
      cycle.Evidence_Review_Status = EVIDENCE_REVIEW_STATUS.NONE;
    } else {
      cycle.Verification_Code = '';
      cycle.Evidence_Review_Status = '';
    }
    cycle.Updated_At = nowStr;
    writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);
    syncedCycleIds.push(cycle.Cycle_ID);

    appendAuditLog(
      ss,
      actor,
      'CYCLE_PROOF_TYPE_SYNCED',
      'CYCLE',
      cycle.Cycle_ID,
      { taskId: taskId, oldProofType: oldProof, newProofType: newProof },
      isDemo,
      config
    );
  });

  if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
  if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return {
    ok: true,
    syncedCount: syncedCycleIds.length,
    skippedCount: skippedCycleIds.length,
    syncedCycleIds: syncedCycleIds,
    skippedCycleIds: skippedCycleIds
  };
}

/**
 * Upgrades an overdue SELF_CONFIRMATION cycle to EVIDENCE_REQUIRED when policy is enabled.
 * Idempotent: preserves Original_Proof_Type, generates deterministic Verification_Code once,
 * and never regenerates codes or duplicate audit logs on repeated runs.
 */
function upgradeCycleToOverdueEvidenceIfNeeded_(ss, tcSheet, cycle, config, actor, nowDate, skipWrite) {
  var now = nowDate instanceof Date ? nowDate : getNow(config);
  var policy = resolveEffectiveProofRequirement(cycle, config, now);
  if (!policy.needsPersistUpgrade) {
    return false;
  }

  if (!cycle.Original_Proof_Type) {
    cycle.Original_Proof_Type = policy.originalProofType || String(cycle.Proof_Type || '').trim().toUpperCase();
  }
  cycle.Overdue_Evidence_Required = 'TRUE';
  if (cycle.Original_Proof_Type === PROOF_TYPE.SELF_CONFIRMATION) {
    cycle.Proof_Type = PROOF_TYPE.EVIDENCE_REQUIRED;
  }
  if (!cycle.Verification_Code) {
    cycle.Verification_Code = generateVerificationCode(cycle.Cycle_ID);
  }
  if (!cycle.Evidence_Review_Status) {
    cycle.Evidence_Review_Status = EVIDENCE_REVIEW_STATUS.NONE;
  }
  cycle.Updated_At = formatTimestampIST(now);

  if (!skipWrite) {
    writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);
  }

  appendAuditLog(
    ss,
    actor || 'SYSTEM_POLICY',
    'OVERDUE_EVIDENCE_REQUIRED_UPGRADE',
    'CYCLE',
    cycle.Cycle_ID,
    {
      taskId: cycle.Task_ID,
      originalProofType: cycle.Original_Proof_Type,
      effectiveProofType: policy.effectiveProofType,
      overdueEvidenceRequired: 'TRUE',
      verificationCode: cycle.Verification_Code
    },
    String(cycle.Is_Demo).toUpperCase() === 'TRUE',
    config
  );

  return true;
}

/**
 * Safely reconciles untouched future PENDING cycles when Recurrence_Type, Recurrence_Days,
 * Recurrence_Mode, or Deadline_Time changes in Task_Master.
 * Preserves completed, overdue, alerted/escalated, and evidence-submitted obligations.
 * Prevents duplicate Cycle_IDs.
 */
function syncRecurrenceConfigChanges(taskIdFilter) {
  return withScriptLock(function () {
    return syncRecurrenceConfigChangesInternal_(getCurrentActorEmail(), getSpreadsheet(), taskIdFilter);
  });
}

function syncRecurrenceConfigChangesInternal_(actorOverride, ssOverride, taskIdFilter) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var actor = actorOverride || getCurrentActorEmail();

  if (typeof assertManagerAuthorized_ === 'function') {
    assertManagerAuthorized_(ss, taskIdFilter || 'TASK_MASTER', actor, config);
  }

  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  if (!tmSheet || !tcSheet) {
    throw new Error('Required sheets missing. Run setupSystem() first.');
  }

  var tasks = readSheetObjects(tmSheet);
  var taskMap = {};
  tasks.forEach(function (t) {
    if (t.Task_ID) taskMap[String(t.Task_ID).trim()] = t;
  });

  var allCycles = readSheetObjects(tcSheet);
  var todayStr = formatDateIST(getNow(config));
  var realNowStr = formatTimestampIST(new Date());
  var existingById = {};
  var cyclesByTaskAndMode = {};

  allCycles.forEach(function (c) {
    var cid = String(c.Cycle_ID || '').trim();
    if (cid) existingById[cid] = true;
    var key = String(c.Task_ID || '').trim() + '::' + (String(c.Is_Demo).toUpperCase() === 'TRUE' ? 'DEMO' : 'LIVE');
    if (!cyclesByTaskAndMode[key]) cyclesByTaskAndMode[key] = [];
    cyclesByTaskAndMode[key].push(c);
  });

  var reconciledIds = [];
  var skippedIds = [];

  Object.keys(cyclesByTaskAndMode).forEach(function (groupKey) {
    var taskId = groupKey.split('::')[0];
    if (taskIdFilter && taskId !== String(taskIdFilter).trim()) return;
    var task = taskMap[taskId];
    if (!task) return;

    var groupCycles = cyclesByTaskAndMode[groupKey].slice().sort(function (a, b) {
      return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
    });

    var recMode = String(task.Recurrence_Mode || RECURRENCE_MODE.FIXED_SCHEDULE).trim().toUpperCase();
    var deadlineTime = normalizeTimeString(
      (task.Deadline_Time !== undefined && task.Deadline_Time !== null && task.Deadline_Time !== '')
        ? task.Deadline_Time
        : (config.TASK_DEADLINE_TIME || '17:00'),
      '17:00'
    );

    for (var i = 0; i < groupCycles.length; i++) {
      var cycle = groupCycles[i];
      var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
      var curDueDate = normalizeDateString(cycle.Due_Date);

      var hasActivity = !!(
        cycle.Completed_At ||
        cycle.Completed_By ||
        cycle.Ticket_ID ||
        cycle.Evidence_File_ID ||
        cycle.Evidence_URL
      );
      var isAlertedOrEscalated =
        String(cycle.Manager_Alert_Sent).toUpperCase() === 'TRUE' ||
        String(cycle.Leadership_Escalated).toUpperCase() === 'TRUE';

      var isEligibleFuturePending =
        cycle.Status === CYCLE_STATUS.PENDING &&
        curDueDate > todayStr &&
        !hasActivity &&
        !isAlertedOrEscalated;

      if (!isEligibleFuturePending) {
        if (cycle.Status !== CYCLE_STATUS.COMPLETED && cycle.Status !== CYCLE_STATUS.EVIDENCE_VERIFIED) {
          skippedIds.push(cycle.Cycle_ID);
        }
        continue;
      }

      var newDueDate = null;
      if (i > 0) {
        var prev = groupCycles[i - 1];
        var refDate = (recMode === RECURRENCE_MODE.COMPLETION_BASED && prev.Completed_At)
          ? normalizeDateString(new Date(prev.Completed_At))
          : normalizeDateString(prev.Due_Date);
        var candidate = calculateNextDueDate(task, refDate, config);
        var guard = 0;
        while (candidate < todayStr && guard < 100) {
          candidate = calculateNextDueDate(task, candidate, config);
          guard++;
        }
        newDueDate = candidate;
      } else {
        newDueDate = calculateNextDueDate(task, null, config);
      }

      var newDueTs = formatTimestampIST(parseDateTimeIST(newDueDate, deadlineTime));
      var curDueTs = (cycle.Due_Timestamp instanceof Date && !isNaN(cycle.Due_Timestamp.getTime()))
        ? formatTimestampIST(cycle.Due_Timestamp)
        : String(cycle.Due_Timestamp || '').trim();

      if (newDueDate === curDueDate && newDueTs === curDueTs) {
        continue;
      }

      var oldCycleId = String(cycle.Cycle_ID || '').trim();
      var newCycleId = generateDeterministicCycleId(task.Task_ID, newDueDate, isDemo);
      if (newCycleId !== oldCycleId && existingById[newCycleId]) {
        skippedIds.push(oldCycleId);
        appendAuditLog(
          ss,
          actor,
          'CYCLE_RECURRENCE_SKIPPED_DUPLICATE',
          'CYCLE',
          oldCycleId,
          { taskId: taskId, targetCycleId: newCycleId },
          isDemo,
          config
        );
        continue;
      }

      delete existingById[oldCycleId];
      existingById[newCycleId] = true;

      cycle.Cycle_ID = newCycleId;
      cycle.Period_Key = newDueDate;
      cycle.Due_Date = newDueDate;
      cycle.Due_Timestamp = newDueTs;
      if (cycle.Verification_Code) {
        cycle.Verification_Code = generateVerificationCode(newCycleId);
      }
      cycle.Updated_At = realNowStr;

      writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);
      reconciledIds.push(newCycleId);

      appendAuditLog(
        ss,
        actor,
        'CYCLE_RECURRENCE_RECONCILED',
        'CYCLE',
        newCycleId,
        {
          taskId: taskId,
          oldCycleId: oldCycleId,
          oldDueDate: curDueDate,
          newDueDate: newDueDate,
          oldDueTimestamp: curDueTs,
          newDueTimestamp: newDueTs
        },
        isDemo,
        config
      );
    }
  });

  if (reconciledIds.length > 0) {
    if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
    if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);
  }

  return {
    ok: true,
    reconciledCount: reconciledIds.length,
    skippedCount: skippedIds.length,
    reconciledCycleIds: reconciledIds,
    skippedCycleIds: skippedIds
  };
}

if (typeof module !== 'undefined') {
  module.exports = {
    calculateNextDueDate: calculateNextDueDate,
    isCycleSatisfiedForRecurrence: isCycleSatisfiedForRecurrence,
    isCycleOpenForEmployee: isCycleOpenForEmployee,
    buildCycleObject: buildCycleObject,
    generateCyclesForAllTasks: generateCyclesForAllTasks,
    generateCyclesForAllTasksInternal_: generateCyclesForAllTasksInternal_,
    ensureNextCycleForTask_: ensureNextCycleForTask_,
    syncEmployeeAssignments: syncEmployeeAssignments,
    syncEmployeeAssignmentsInternal_: syncEmployeeAssignmentsInternal_,
    syncProofTypeChanges: syncProofTypeChanges,
    syncProofTypeChangesInternal_: syncProofTypeChangesInternal_,
    syncRecurrenceConfigChanges: syncRecurrenceConfigChanges,
    syncRecurrenceConfigChangesInternal_: syncRecurrenceConfigChangesInternal_,
    upgradeCycleToOverdueEvidenceIfNeeded_: upgradeCycleToOverdueEvidenceIfNeeded_,
    inspectAndRepairDeadlines: inspectAndRepairDeadlines,
    inspectAndRepairDeadlinesInternal_: inspectAndRepairDeadlinesInternal_
  };
}
