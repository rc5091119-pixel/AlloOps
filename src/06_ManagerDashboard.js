/**
 * AlloOps — Manager Dashboard Builder & Overdue Acknowledgement Service
 */

var MGR_QUEUE_HEADERS = [
  'Cycle_ID',
  'Task_Name',
  'Assigned_To',
  'Due_Date',
  'Status',
  'Evidence_URL',
  'Evidence_Review_Status',
  'Manager_Alert_Sent',
  'Manager_Ack_Status',
  'Manager_Ack_At',
  'Manager_Comments',
  'Corrective_Action',
  'Leadership_Escalated',
  'Escalation_Reason'
];

/**
 * Public sidebar/UI entry point: records manager acknowledgement using Google Session identity.
 * Never marks the underlying employee task as completed.
 */
function acknowledgeOverdueCycle(cycleId, comments, correctiveAction) {
  return withScriptLock(function () {
    return acknowledgeOverdueCycleInternal_(cycleId, comments, correctiveAction, getCurrentActorEmail(), getSpreadsheet());
  });
}

function acknowledgeOverdueCycleInternal_(cycleId, comments, correctiveAction, actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var cycle = findCycleById_(tcSheet, cycleId);
  if (!cycle) throw new Error('Cycle not found: ' + cycleId);

  var actor = actorOverride || getCurrentActorEmail();
  var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
  assertManagerAuthorized_(ss, cycleId, actor, config);

  var cleanComments = String(comments || '').trim();
  var cleanAction = String(correctiveAction || '').trim();
  if (!cleanComments && !cleanAction) {
    throw new Error('Please enter manager comments or a corrective action to acknowledge.');
  }

  var nowStr = formatTimestampIST(getNow(config));
  cycle.Manager_Ack_Status = ACK_STATUS.ACKNOWLEDGED;
  cycle.Manager_Ack_By = actor;
  cycle.Manager_Ack_At = nowStr;
  cycle.Manager_Comments = cleanComments;
  cycle.Corrective_Action = cleanAction;
  cycle.Updated_At = nowStr;

  // Explicit safeguard: acknowledgement does NOT mark employee task completed
  writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);

  appendAuditLog(
    ss,
    actor,
    'MANAGER_ACKNOWLEDGED',
    'CYCLE',
    cycleId,
    {
      comments: cleanComments,
      correctiveAction: cleanAction,
      underlyingStatus: cycle.Status
    },
    isDemo,
    config
  );

  if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return {
    ok: true,
    cycleId: cycleId,
    ackStatus: cycle.Manager_Ack_Status,
    ackAt: cycle.Manager_Ack_At,
    underlyingStatus: cycle.Status
  };
}

/**
 * Rebuilds the Manager_Dashboard sheet with KPIs, employee-wise summary,
 * actionable overdue/evidence queue, and upcoming deadlines.
 */
function refreshManagerDashboard(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var sheet = ss.getSheetByName(SHEETS.MANAGER_DASHBOARD);
  if (!sheet) return;

  var config = loadConfig(ss);
  var isDemo = String(config.DEMO_MODE).toUpperCase() === 'TRUE';
  var nowMgr = getNow(config);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var tasks = tmSheet ? readSheetObjects(tmSheet) : [];

  var cycles = readSheetObjects(tcSheet).filter(function (c) {
    return (String(c.Is_Demo).toUpperCase() === 'TRUE') === isDemo;
  });

  var counts = {
    total: cycles.length,
    pending: 0,
    overdue: 0,
    completed: 0,
    evidenceReview: 0,
    escalated: 0
  };

  var byEmployee = {};
  var queue = [];
  var dueToday = [];
  var upcoming = [];
  var completedList = [];
  var prevCycleById = buildPrevCycleMap(cycles);

  cycles.forEach(function (c) {
    var emp = String(c.Assigned_To || 'Unassigned').trim();
    if (!byEmployee[emp]) {
      byEmployee[emp] = { employee: emp, total: 0, pending: 0, overdue: 0, completed: 0, escalated: 0 };
    }
    byEmployee[emp].total++;

    var cls = classifyCycleForDashboard(c, nowMgr, prevCycleById[c.Cycle_ID]);
    if (cls === 'DUE_TODAY' || cls === 'PENDING') {
      counts.pending++;
      byEmployee[emp].pending++;
      dueToday.push(c);
    } else if (cls === 'UPCOMING') {
      counts.pending++;
      byEmployee[emp].pending++;
      upcoming.push(c);
    } else if (cls === 'OVERDUE') {
      counts.overdue++;
      byEmployee[emp].overdue++;
      queue.push(c);
    } else if (cls === 'COMPLETED') {
      counts.completed++;
      byEmployee[emp].completed++;
      completedList.push(c);
    } else if (cls === 'EVIDENCE_PENDING') {
      counts.evidenceReview++;
      queue.push(c);
      completedList.push(c);
    }

    if (String(c.Leadership_Escalated).toUpperCase() === 'TRUE') {
      counts.escalated++;
      byEmployee[emp].escalated++;
    }
  });

  var lastRow = Math.max(sheet.getLastRow(), 60);
  resetDashboardSheetPresentation_(sheet, lastRow, MGR_QUEUE_HEADERS.length);

  // Title & Mode
  sheet.getRange('A1').setValue('AlloOps — Centralized Manager Dashboard');
  sheet.getRange('K1').setValue('Mode: ' + (isDemo ? 'DEMO' : 'LIVE'));

  // KPI Block
  sheet.getRange('A3:F3').setValues([['Total Cycles', 'Pending', 'Overdue / Rejected', 'Completed / Verified', 'Evidence Pending Review', 'Leadership Escalated']]);
  sheet.getRange('A4:F4').setValues([[counts.total, counts.pending, counts.overdue, counts.completed, counts.evidenceReview, counts.escalated]]);

  // Employee-wise Summary
  sheet.getRange('A6').setValue('Employee-Wise Task Status');
  sheet.getRange('A7:F7').setValues([['Employee', 'Total', 'Pending', 'Overdue', 'Completed', 'Escalated']]);
  var empRows = Object.keys(byEmployee).sort().map(function (k) {
    var e = byEmployee[k];
    return [e.employee, e.total, e.pending, e.overdue, e.completed, e.escalated];
  });
  if (empRows.length > 0) {
    sheet.getRange(8, 1, empRows.length, 6).setValues(empRows);
  } else {
    sheet.getRange(8, 1).setValue('No task cycles recorded yet.');
  }

  // 1. Overdue, Escalated & Evidence Review Queue
  var queueTitleRow = 8 + Math.max(empRows.length, 1) + 2;
  sheet.getRange(queueTitleRow, 1).setValue('1. Overdue, Escalated & Evidence Review Queue (Use AlloOps > Manager Review Sidebar to Acknowledge / Approve)');
  var queueHeaderRow = queueTitleRow + 1;
  sheet.getRange(queueHeaderRow, 1, 1, MGR_QUEUE_HEADERS.length).setValues([MGR_QUEUE_HEADERS]);

  if (queue.length > 0) {
    var qRows = queue.map(function (c) {
      return [
        c.Cycle_ID,
        c.Task_Name,
        c.Assigned_To,
        c.Due_Date,
        c.Status,
        c.Evidence_URL || '',
        c.Evidence_Review_Status || '',
        c.Manager_Alert_Sent || 'FALSE',
        c.Manager_Ack_Status || ACK_STATUS.NONE,
        c.Manager_Ack_At || '',
        c.Manager_Comments || '',
        c.Corrective_Action || '',
        c.Leadership_Escalated || 'FALSE',
        c.Escalation_Reason || ''
      ];
    });
    sheet.getRange(queueHeaderRow + 1, 1, qRows.length, MGR_QUEUE_HEADERS.length).setValues(qRows);
  } else {
    sheet.getRange(queueHeaderRow + 1, 1).setValue('No overdue tasks or pending evidence reviews.');
  }

  var now = getNow(config);
  // 2. Pending / Active Tasks (Within Action Window)
  var todayTitleRow = queueHeaderRow + 1 + Math.max(queue.length, 1) + 2;
  sheet.getRange(todayTitleRow, 1).setValue('2. Pending / Active Tasks (Within Action Window)');
  var todayHeaderRow = todayTitleRow + 1;
  sheet.getRange(todayHeaderRow, 1, 1, 7).setValues([['Cycle_ID', 'Task_Name', 'Assigned_To', 'Available_From', 'Due_Date', 'Due_Timestamp', 'Proof_Type']]);
  if (dueToday.length > 0) {
    dueToday.sort(function (a, b) { return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date)); });
    var todayRows = dueToday.map(function (c) {
      var effProof = resolveEffectiveProofRequirement(c, config, now).effectiveProofType;
      return [
        c.Cycle_ID,
        c.Task_Name,
        c.Assigned_To,
        normalizeDateString(c.Available_From) || normalizeDateString(c.Due_Date),
        normalizeDateString(c.Due_Date),
        c.Due_Timestamp,
        effProof
      ];
    });
    sheet.getRange(todayHeaderRow + 1, 1, todayRows.length, 7).setValues(todayRows);
  } else {
    sheet.getRange(todayHeaderRow + 1, 1).setValue('No active pending tasks awaiting employee action.');
  }

  // 3. Upcoming Scheduled Cycles (Before Action Window) + COMPLETION_BASED notes
  var upTitleRow = todayHeaderRow + 1 + Math.max(dueToday.length, 1) + 2;
  sheet.getRange(upTitleRow, 1).setValue('3. Upcoming Scheduled Cycles (Before Action Window)');
  var upHeaderRow = upTitleRow + 1;
  sheet.getRange(upHeaderRow, 1, 1, 7).setValues([['Cycle_ID', 'Task_Name', 'Assigned_To', 'Available_From', 'Due_Date', 'Due_Timestamp', 'Proof_Type']]);
  upcoming.sort(function (a, b) { return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date)); });
  var upRows = upcoming.slice(0, 20).map(function (c) {
    var effProof = resolveEffectiveProofRequirement(c, config, now).effectiveProofType;
    return [
      c.Cycle_ID,
      c.Task_Name,
      c.Assigned_To,
      normalizeDateString(c.Available_From) || normalizeDateString(c.Due_Date),
      normalizeDateString(c.Due_Date),
      c.Due_Timestamp,
      effProof
    ];
  });
  var cbNotes = buildCompletionBasedPendingNotes_(tasks, cycles, 'ALL');
  cbNotes.forEach(function (noteRow) {
    upRows.push([
      noteRow[0],
      noteRow[1],
      noteRow[2],
      '—',
      '—',
      noteRow[6],
      noteRow[7]
    ]);
  });
  if (upRows.length > 0) {
    sheet.getRange(upHeaderRow + 1, 1, upRows.length, 7).setValues(upRows);
  } else {
    sheet.getRange(upHeaderRow + 1, 1).setValue('No upcoming future cycles scheduled.');
  }

  // 4. Completed & Submitted Tasks
  var compTitleRow = upHeaderRow + 1 + Math.max(upRows.length, 1) + 2;
  sheet.getRange(compTitleRow, 1).setValue('4. Completed & Submitted Tasks');
  var compHeaderRow = compTitleRow + 1;
  var compHeaders = ['Cycle_ID', 'Task_Name', 'Assigned_To', 'Due_Date', 'Status', 'Completed_At', 'Completed_By', 'Evidence_Review_Status'];
  sheet.getRange(compHeaderRow, 1, 1, compHeaders.length).setValues([compHeaders]);
  if (completedList.length > 0) {
    completedList.sort(function (a, b) {
      return String(b.Updated_At || b.Due_Date).localeCompare(String(a.Updated_At || a.Due_Date));
    });
    var compRows = completedList.slice(0, 20).map(function (c) {
      return [
        c.Cycle_ID,
        c.Task_Name,
        c.Assigned_To,
        normalizeDateString(c.Due_Date),
        c.Status,
        c.Completed_At || '',
        c.Completed_By || '',
        c.Evidence_Review_Status || ''
      ];
    });
    sheet.getRange(compHeaderRow + 1, 1, compRows.length, compHeaders.length).setValues(compRows);
  } else {
    sheet.getRange(compHeaderRow + 1, 1).setValue('No completed or submitted tasks yet.');
  }

  formatManagerDashboard_(sheet, queueTitleRow, queueHeaderRow, todayTitleRow, todayHeaderRow, upTitleRow, upHeaderRow, compTitleRow, compHeaderRow, compHeaders.length);
}

function formatManagerDashboard_(sheet, queueTitleRow, queueHeaderRow, todayTitleRow, todayHeaderRow, upTitleRow, upHeaderRow, compTitleRow, compHeaderRow, compColCount) {
  try {
    sheet.getRange('A1:N1').setBackground(COLORS.HEADER_BG).setFontColor(COLORS.HEADER_FG).setFontWeight('bold').setFontSize(13);
    sheet.getRange('A3:F3').setBackground(COLORS.SUBHEADER_BG).setFontWeight('bold');
    sheet.getRange('A4:F4').setFontWeight('bold').setFontSize(12);
    sheet.getRange('A6').setFontWeight('bold').setFontSize(11);
    sheet.getRange('A7:F7').setBackground(COLORS.HEADER_BG).setFontColor(COLORS.HEADER_FG).setFontWeight('bold');
    sheet.getRange(queueTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(queueHeaderRow, 1, 1, MGR_QUEUE_HEADERS.length).setBackground(COLORS.HEADER_BG).setFontColor(COLORS.HEADER_FG).setFontWeight('bold');
    sheet.getRange(todayTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(todayHeaderRow, 1, 1, 7).setBackground(COLORS.SUBHEADER_BG).setFontWeight('bold');
    sheet.getRange(upTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(upHeaderRow, 1, 1, 7).setBackground(COLORS.SUBHEADER_BG).setFontWeight('bold');
    sheet.getRange(compTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(compHeaderRow, 1, 1, compColCount).setBackground(COLORS.SUBHEADER_BG).setFontWeight('bold');
  } catch (e) {}
}

/**
 * Public sidebar entry point: strictly restricted to authorized Manager / Leadership.
 */
function getManagerSidebarData() {
  return getManagerSidebarDataInternal_(getCurrentActorEmail(), getSpreadsheet());
}

function getManagerSidebarDataInternal_(actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var actor = actorOverride || getCurrentActorEmail();
  assertManagerAuthorized_(ss, 'MANAGER_SIDEBAR', actor, config);

  var isDemo = String(config.DEMO_MODE).toUpperCase() === 'TRUE';
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);

  var cycles = readSheetObjects(tcSheet).filter(function (c) {
    return (String(c.Is_Demo).toUpperCase() === 'TRUE') === isDemo;
  });

  var overdueQueue = cycles.filter(function (c) {
    return c.Status === CYCLE_STATUS.OVERDUE || c.Status === CYCLE_STATUS.EVIDENCE_REJECTED || String(c.Leadership_Escalated).toUpperCase() === 'TRUE';
  });

  var evidenceQueue = cycles.filter(function (c) {
    return c.Status === CYCLE_STATUS.EVIDENCE_SUBMITTED;
  });

  return {
    isDemo: !!isDemo,
    overdueQueue: overdueQueue.map(function (c) {
      return {
        cycleId: String(c.Cycle_ID || ''),
        taskName: String(c.Task_Name || ''),
        assignedTo: String(c.Assigned_To || ''),
        dueDate: normalizeDateString(c.Due_Date),
        status: String(c.Status || ''),
        ackStatus: String(c.Manager_Ack_Status || ACK_STATUS.NONE),
        escalated: String(c.Leadership_Escalated).toUpperCase() === 'TRUE',
        comments: String(c.Manager_Comments || ''),
        correctiveAction: String(c.Corrective_Action || '')
      };
    }),
    evidenceQueue: evidenceQueue.map(function (c) {
      var compAt = (c.Completed_At instanceof Date && !isNaN(c.Completed_At.getTime()))
        ? formatTimestampIST(c.Completed_At)
        : String(c.Completed_At || '');
      return {
        cycleId: String(c.Cycle_ID || ''),
        taskName: String(c.Task_Name || ''),
        assignedTo: String(c.Assigned_To || ''),
        dueDate: normalizeDateString(c.Due_Date),
        ticketId: String(c.Ticket_ID || ''),
        verificationCode: String(c.Verification_Code || ''),
        evidenceUrl: String(c.Evidence_URL || ''),
        completedAt: compAt
      };
    })
  };
}

if (typeof module !== 'undefined') {
  module.exports = {
    MGR_QUEUE_HEADERS: MGR_QUEUE_HEADERS,
    acknowledgeOverdueCycle: acknowledgeOverdueCycle,
    acknowledgeOverdueCycleInternal_: acknowledgeOverdueCycleInternal_,
    refreshManagerDashboard: refreshManagerDashboard,
    getManagerSidebarData: getManagerSidebarData,
    getManagerSidebarDataInternal_: getManagerSidebarDataInternal_
  };
}
