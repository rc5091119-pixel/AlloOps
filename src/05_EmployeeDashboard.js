/**
 * AlloOps — Employee Dashboard Builder & Single-Point Inline Edit Handler
 */

var EMP_DASH = {
  FILTER_CELL: 'B2',
  HEADER_ROW: 5,
  DATA_START_ROW: 6,
  COL_CYCLE_ID: 1,
  COL_TASK_NAME: 2,
  COL_ASSIGNED_TO: 3,
  COL_RECURRENCE: 4,
  COL_DUE_DATE: 5,
  COL_STATUS: 6,
  COL_PROOF_INFO: 7,
  COL_TICKET_INPUT: 8,
  COL_DAILY_CONFIRM: 9,
  COL_EVIDENCE_URL: 10,
  COL_NOTES: 11
};

var EMP_DASH_HEADERS = [
  'Cycle_ID',
  'Task_Name',
  'Assigned_To',
  'Recurrence',
  'Due_Date',
  'Status',
  'Required_Proof / Code',
  'Enter_Ticket_ID',
  'Confirm_Daily',
  'Evidence_URL',
  'Notes / Rejection_Reason'
];

/**
 * Rebuilds the Employee_Dashboard sheet from Task_Master and Task_Cycles.
 */
function refreshEmployeeDashboard(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var sheet = ss.getSheetByName(SHEETS.EMPLOYEE_DASHBOARD);
  if (!sheet) return;

  var config = loadConfig(ss);
  var isDemo = String(config.DEMO_MODE).toUpperCase() === 'TRUE';

  var selectedEmployee = String(sheet.getRange(EMP_DASH.FILTER_CELL).getValue() || 'ALL').trim();
  if (!selectedEmployee) selectedEmployee = 'ALL';

  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var tasks = readSheetObjects(tmSheet);
  var taskMap = {};
  var employeeNames = ['ALL'];
  var seenEmp = {};
  tasks.forEach(function (t) {
    taskMap[t.Task_ID] = t;
    var emp = String(t.Assigned_To || '').trim();
    if (emp && !seenEmp[emp]) {
      seenEmp[emp] = true;
      employeeNames.push(emp);
    }
  });

  var allCycles = readSheetObjects(tcSheet).filter(function (c) {
    return (String(c.Is_Demo).toUpperCase() === 'TRUE') === isDemo;
  });

  var filteredCycles = allCycles.filter(function (c) {
    if (selectedEmployee === 'ALL') return true;
    return String(c.Assigned_To || '').trim() === selectedEmployee;
  });

  var nowDash = getNow(config);
  var prevCycleById = buildPrevCycleMap(allCycles);

  var overdue = filteredCycles.filter(function (c) {
    return classifyCycleForDashboard(c, nowDash, prevCycleById[c.Cycle_ID]) === 'OVERDUE';
  }).sort(function (a, b) {
    return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
  });

  var pending = filteredCycles.filter(function (c) {
    var cls = classifyCycleForDashboard(c, nowDash, prevCycleById[c.Cycle_ID]);
    return cls === 'DUE_TODAY' || cls === 'PENDING';
  }).sort(function (a, b) {
    return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
  });

  var upcoming = filteredCycles.filter(function (c) {
    return classifyCycleForDashboard(c, nowDash, prevCycleById[c.Cycle_ID]) === 'UPCOMING';
  }).sort(function (a, b) {
    return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
  });

  var history = filteredCycles.filter(function (c) {
    var cls = classifyCycleForDashboard(c, nowDash, prevCycleById[c.Cycle_ID]);
    return cls === 'COMPLETED' || cls === 'EVIDENCE_PENDING';
  }).sort(function (a, b) {
    return String(b.Updated_At || b.Due_Date).localeCompare(String(a.Updated_At || a.Due_Date));
  }).slice(0, 20);

  // Reset content, formatting, validations, checkboxes, and conditional formatting cleanly
  var lastRow = Math.max(sheet.getLastRow(), 50);
  resetDashboardSheetPresentation_(sheet, lastRow, EMP_DASH_HEADERS.length);

  // Banner
  sheet.getRange('A1').setValue('AlloOps — Employee Task Operating Dashboard');
  sheet.getRange('A2').setValue('Filter by Employee:');
  sheet.getRange(EMP_DASH.FILTER_CELL).setValue(selectedEmployee);
  sheet.getRange('D2').setValue('Mode:');
  sheet.getRange('E2').setValue(isDemo ? 'DEMO' : 'LIVE');
  sheet.getRange('A3').setValue(
    'Instructions: Enter Ticket ID in Col H (Portal Tasks) or check Col I (Self-Confirmation Daily Tasks). Note: Cell B2 is a shared Manager-controlled filter; employees should use AlloOps > Employee Action Sidebar for an independent personal view & Screenshot Evidence upload.'
  );

  var now = getNow(config);

  // 1. Overdue Tasks section (starts at EMP_DASH.HEADER_ROW / DATA_START_ROW)
  var overdueTitleRow = EMP_DASH.HEADER_ROW - 1;
  sheet.getRange(overdueTitleRow, 1).setValue('1. Overdue Tasks (Action Required)');
  sheet.getRange(EMP_DASH.HEADER_ROW, 1, 1, EMP_DASH_HEADERS.length).setValues([EMP_DASH_HEADERS]);
  writeEmployeeActionSection_(sheet, EMP_DASH.DATA_START_ROW, overdue, taskMap, config, now, 'No overdue tasks for this filter.');

  // 2. Pending / Active Tasks section (within Action Window)
  var pendingTitleRow = EMP_DASH.DATA_START_ROW + Math.max(overdue.length, 1) + 2;
  sheet.getRange(pendingTitleRow, 1).setValue('2. Pending / Active Tasks (Within Action Window)');
  var pendingHeaderRow = pendingTitleRow + 1;
  sheet.getRange(pendingHeaderRow, 1, 1, EMP_DASH_HEADERS.length).setValues([EMP_DASH_HEADERS]);
  var pendingDataStartRow = pendingHeaderRow + 1;
  writeEmployeeActionSection_(sheet, pendingDataStartRow, pending, taskMap, config, now, 'No pending or active tasks for this filter.');

  // 3. Upcoming Scheduled Cycles section (before Action Window, read-only)
  var upcomingTitleRow = pendingDataStartRow + Math.max(pending.length, 1) + 2;
  sheet.getRange(upcomingTitleRow, 1).setValue('3. Upcoming Scheduled Cycles (Before Action Window — Read-Only)');
  var upcomingHeaderRow = upcomingTitleRow + 1;
  var upcomingHeaders = ['Cycle_ID', 'Task_Name', 'Assigned_To', 'Recurrence', 'Available_From', 'Due_Date', 'Status', 'Required_Proof'];
  sheet.getRange(upcomingHeaderRow, 1, 1, upcomingHeaders.length).setValues([upcomingHeaders]);

  var upRows = upcoming.map(function (c) {
    var task = taskMap[c.Task_ID] || {};
    var recLabel = task.Recurrence_Type === RECURRENCE_TYPE.WORKING_DAILY
      ? 'Daily (Working Days)'
      : ('Every ' + (task.Recurrence_Days || '?') + ' days');
    return [
      c.Cycle_ID,
      c.Task_Name,
      c.Assigned_To,
      recLabel,
      normalizeDateString(c.Available_From) || normalizeDateString(c.Due_Date),
      normalizeDateString(c.Due_Date),
      'UPCOMING (' + c.Status + ')',
      c.Proof_Type
    ];
  });

  // Conditional message for COMPLETION_BASED tasks with an outstanding incomplete cycle
  var completionBasedNotes = buildCompletionBasedPendingNotes_(tasks, filteredCycles, selectedEmployee);
  completionBasedNotes.forEach(function (noteRow) {
    upRows.push(noteRow);
  });

  if (upRows.length > 0) {
    sheet.getRange(upcomingHeaderRow + 1, 1, upRows.length, upcomingHeaders.length).setValues(upRows);
  } else {
    sheet.getRange(upcomingHeaderRow + 1, 1).setValue('No upcoming future cycles scheduled.');
  }

  // 4. Completed & Submitted Tasks section
  var historyTitleRow = upcomingHeaderRow + 1 + Math.max(upRows.length, 1) + 2;
  sheet.getRange(historyTitleRow, 1).setValue('4. Completed & Submitted Tasks (Read-Only)');
  var histHeaderRow = historyTitleRow + 1;
  var histHeaders = ['Cycle_ID', 'Task_Name', 'Assigned_To', 'Due_Date', 'Status', 'Ticket_ID', 'Completed_At', 'Completed_By', 'Evidence_Review_Status', 'Evidence_URL', 'Notes'];
  sheet.getRange(histHeaderRow, 1, 1, histHeaders.length).setValues([histHeaders]);

  if (history.length > 0) {
    var histRows = history.map(function (c) {
      return [
        c.Cycle_ID,
        c.Task_Name,
        c.Assigned_To,
        normalizeDateString(c.Due_Date),
        c.Status,
        c.Ticket_ID || '',
        c.Completed_At || '',
        c.Completed_By || '',
        c.Evidence_Review_Status || '',
        c.Evidence_URL || '',
        c.Evidence_Review_Notes || ''
      ];
    });
    sheet.getRange(histHeaderRow + 1, 1, histRows.length, histHeaders.length).setValues(histRows);
  } else {
    sheet.getRange(histHeaderRow + 1, 1).setValue('No completed or submitted tasks yet.');
  }

  formatEmployeeDashboard_(
    sheet,
    employeeNames,
    overdueTitleRow,
    overdue.length,
    pendingTitleRow,
    pendingHeaderRow,
    pendingDataStartRow,
    pending.length,
    upcomingTitleRow,
    upcomingHeaderRow,
    upcomingHeaders.length,
    historyTitleRow,
    histHeaderRow
  );
}

/**
 * Writes an actionable section (Overdue or Pending/Active) and adds checkboxes
 * only for rows whose effective proof requirement is SELF_CONFIRMATION.
 */
function writeEmployeeActionSection_(sheet, startRow, cycles, taskMap, config, now, emptyMsg) {
  if (!cycles || cycles.length === 0) {
    sheet.getRange(startRow, 1).setValue(emptyMsg);
    return;
  }

  var rows = cycles.map(function (c) {
    var task = taskMap[c.Task_ID] || {};
    var recLabel = task.Recurrence_Type === RECURRENCE_TYPE.WORKING_DAILY
      ? 'Daily (Working Days)'
      : ('Every ' + (task.Recurrence_Days || '?') + ' days');
    var policy = resolveEffectiveProofRequirement(c, config, now);
    var effProof = policy.effectiveProofType;
    var effCode = c.Verification_Code || (policy.requiresEvidence ? generateVerificationCode(c.Cycle_ID) : '');
    var proofInfo = effProof;
    if (effProof === PROOF_TYPE.TICKET_ID_AND_EVIDENCE) {
      proofInfo = 'TICKET_ID + EVIDENCE (Code: ' + effCode + ' — use Employee Sidebar)';
    } else if (effProof === PROOF_TYPE.EVIDENCE_REQUIRED && effCode) {
      proofInfo = 'EVIDENCE_REQUIRED (Code: ' + effCode + ')';
    } else if (effProof === PROOF_TYPE.TICKET_ID) {
      proofInfo = 'TICKET_ID (enter in Col H)';
    } else if (effProof === PROOF_TYPE.SELF_CONFIRMATION) {
      proofInfo = 'SELF_CONFIRMATION (check Col I)';
    }

    return [
      c.Cycle_ID,
      c.Task_Name,
      c.Assigned_To,
      recLabel,
      c.Due_Date,
      c.Status,
      proofInfo,
      c.Ticket_ID || '',
      false,
      c.Evidence_URL || '',
      c.Evidence_Review_Notes || ''
    ];
  });
  sheet.getRange(startRow, 1, rows.length, EMP_DASH_HEADERS.length).setValues(rows);

  if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.newDataValidation) {
    for (var r = 0; r < cycles.length; r++) {
      var rowPolicy = resolveEffectiveProofRequirement(cycles[r], config, now);
      if (rowPolicy.effectiveProofType === PROOF_TYPE.SELF_CONFIRMATION) {
        try {
          sheet.getRange(startRow + r, EMP_DASH.COL_DAILY_CONFIRM).insertCheckboxes();
        } catch (e) {}
      } else {
        sheet.getRange(startRow + r, EMP_DASH.COL_DAILY_CONFIRM).setValue('');
      }
    }
  }
}

/**
 * Returns informational rows explaining when the next cycle will be scheduled
 * for COMPLETION_BASED tasks that still have an outstanding incomplete cycle.
 */
function buildCompletionBasedPendingNotes_(tasks, cycles, selectedEmployee) {
  var notes = [];
  var openByTask = {};
  (cycles || []).forEach(function (c) {
    if (c.Status !== CYCLE_STATUS.COMPLETED && c.Status !== CYCLE_STATUS.EVIDENCE_VERIFIED) {
      openByTask[c.Task_ID] = c;
    }
  });

  (tasks || []).forEach(function (task) {
    if (String(task.Active).toUpperCase() !== 'TRUE') return;
    if (task.Recurrence_Mode !== RECURRENCE_MODE.COMPLETION_BASED) return;
    if (selectedEmployee && selectedEmployee !== 'ALL' && String(task.Assigned_To || '').trim() !== selectedEmployee) {
      return;
    }
    var openCycle = openByTask[task.Task_ID];
    if (!openCycle) return;

    var recLabel = task.Recurrence_Type === RECURRENCE_TYPE.WORKING_DAILY
      ? 'Daily (Working Days)'
      : ('Every ' + (task.Recurrence_Days || '?') + ' days');
    var daysInfo = task.Recurrence_Type === RECURRENCE_TYPE.WORKING_DAILY
      ? 'next working day'
      : ((task.Recurrence_Days || '?') + ' day(s)');
    notes.push([
      '(After Completion)',
      task.Task_Name,
      task.Assigned_To,
      recLabel,
      '—',
      '—',
      'AWAITING COMPLETION',
      'Next cycle will be scheduled ' + daysInfo + ' after ' + openCycle.Cycle_ID + ' is completed/verified.'
    ]);
  });

  return notes;
}

function formatEmployeeDashboard_(
  sheet,
  employeeNames,
  overdueTitleRow,
  overdueCount,
  pendingTitleRow,
  pendingHeaderRow,
  pendingDataStartRow,
  pendingCount,
  upcomingTitleRow,
  upcomingHeaderRow,
  upcomingColCount,
  historyTitleRow,
  histHeaderRow
) {
  try {
    sheet.getRange('A1:K1').setBackground(COLORS.HEADER_BG).setFontColor(COLORS.HEADER_FG).setFontWeight('bold').setFontSize(13);
    sheet.getRange('A2:E2').setBackground(COLORS.SUBHEADER_BG).setFontWeight('bold');
    sheet.getRange('A3:K3').setBackground(COLORS.MUTED_BG).setFontStyle('italic');
    if (sheet.getRange('A3').setWrap) sheet.getRange('A3').setWrap(true);

    sheet.getRange(overdueTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(EMP_DASH.HEADER_ROW, 1, 1, EMP_DASH_HEADERS.length)
      .setBackground(COLORS.HEADER_BG)
      .setFontColor(COLORS.HEADER_FG)
      .setFontWeight('bold');

    sheet.getRange(pendingTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(pendingHeaderRow, 1, 1, EMP_DASH_HEADERS.length)
      .setBackground(COLORS.HEADER_BG)
      .setFontColor(COLORS.HEADER_FG)
      .setFontWeight('bold');

    sheet.getRange(upcomingTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(upcomingHeaderRow, 1, 1, upcomingColCount)
      .setBackground(COLORS.SUBHEADER_BG)
      .setFontWeight('bold');

    sheet.getRange(historyTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(histHeaderRow, 1, 1, EMP_DASH_HEADERS.length)
      .setBackground(COLORS.SUBHEADER_BG)
      .setFontWeight('bold');

    // Sensible column widths for readability
    if (sheet.setColumnWidth) {
      var widths = [175, 190, 120, 145, 105, 130, 210, 135, 110, 220, 200];
      for (var w = 0; w < widths.length; w++) {
        sheet.setColumnWidth(w + 1, widths[w]);
      }
    }

    if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.newDataValidation) {
      var empRule = SpreadsheetApp.newDataValidation()
        .requireValueInList(employeeNames, true)
        .setAllowInvalid(false)
        .build();
      sheet.getRange(EMP_DASH.FILTER_CELL).setDataValidation(empRule);

      var statusRanges = [];
      if (overdueCount > 0) {
        statusRanges.push(sheet.getRange(EMP_DASH.DATA_START_ROW, EMP_DASH.COL_STATUS, overdueCount, 1));
      }
      if (pendingCount > 0) {
        statusRanges.push(sheet.getRange(pendingDataStartRow, EMP_DASH.COL_STATUS, pendingCount, 1));
      }
      if (statusRanges.length > 0) {
        var rules = [
          SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CYCLE_STATUS.PENDING).setBackground(COLORS.PENDING_BG).setFontColor(COLORS.PENDING_FG).setRanges(statusRanges).build(),
          SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CYCLE_STATUS.OVERDUE).setBackground(COLORS.OVERDUE_BG).setFontColor(COLORS.OVERDUE_FG).setRanges(statusRanges).build(),
          SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CYCLE_STATUS.EVIDENCE_REJECTED).setBackground(COLORS.EVIDENCE_REJECTED_BG).setFontColor(COLORS.EVIDENCE_REJECTED_FG).setRanges(statusRanges).build()
        ];
        sheet.setConditionalFormatRules(rules);
      }
    }
  } catch (e) {
    // Ignore in minimal mock environment
  }
}

/**
 * Public sidebar entry point: enforces role-based personal view for employees.
 * Derives identity strictly from Google Session.
 */
function getEmployeeSidebarData(employeeFilter) {
  return getEmployeeSidebarDataInternal_(employeeFilter, getCurrentActorEmail(), getSpreadsheet());
}

function getUserSidebarPref_(key) {
  try {
    if (typeof PropertiesService !== 'undefined' && PropertiesService.getUserProperties) {
      return PropertiesService.getUserProperties().getProperty(key);
    }
  } catch (e) {}
  return null;
}

function setUserSidebarPref_(key, val) {
  try {
    if (typeof PropertiesService !== 'undefined' && PropertiesService.getUserProperties) {
      PropertiesService.getUserProperties().setProperty(key, String(val));
    }
  } catch (e) {}
}

function getEmployeeSidebarDataInternal_(employeeFilter, actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var isDemo = String(config.DEMO_MODE).toUpperCase() === 'TRUE';
  var actor = actorOverride || getCurrentActorEmail();
  var roleCtx = getUserRoleContext(actor, ss);

  if (!roleCtx.isAuthenticated) {
    if (String(config.ALLOW_UNAUTHENTICATED_EDIT_FALLBACK).toUpperCase() !== 'TRUE') {
      appendAuditLog(ss, 'unknown', 'UNAUTHORIZED_SIDEBAR_ACCESS', 'SIDEBAR', 'EmployeeSidebar', { reason: 'Session identity unavailable' }, isDemo, config);
      throw new Error('User identity unavailable from Google Session. Please sign in with your authorized Google account.');
    }
  } else if (roleCtx.role === 'UNAUTHORIZED') {
    appendAuditLog(ss, actor, 'UNAUTHORIZED_SIDEBAR_ACCESS', 'SIDEBAR', 'EmployeeSidebar', { reason: 'Unrecognized email' }, isDemo, config);
    throw new Error('Access denied for ' + actor + '. Your account is not assigned to any task or configured as Manager.');
  }

  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);

  var employees = [];
  var isStrictEmployee = !!(roleCtx.isAuthenticated && !roleCtx.isManager);
  var selectedFilter = 'ALL';
  if (isStrictEmployee) {
    employees = roleCtx.assignedEmployeeNames.slice();
    selectedFilter = employees[0] || roleCtx.email;
  } else {
    var tasks = readSheetObjects(tmSheet);
    var seen = {};
    tasks.forEach(function (t) {
      if (t.Assigned_To && !seen[t.Assigned_To]) {
        seen[t.Assigned_To] = true;
        employees.push(t.Assigned_To);
      }
    });
    if (employeeFilter !== undefined && employeeFilter !== null && String(employeeFilter).trim() !== '') {
      selectedFilter = String(employeeFilter).trim();
      setUserSidebarPref_('ALLOOPS_EMP_SIDEBAR_FILTER', selectedFilter);
    } else {
      selectedFilter = getUserSidebarPref_('ALLOOPS_EMP_SIDEBAR_FILTER') || 'ALL';
    }
  }

  var nowEmpSide = getNow(config);
  var allSideCycles = readSheetObjects(tcSheet).filter(function (c) {
    return (String(c.Is_Demo).toUpperCase() === 'TRUE') === isDemo;
  });
  var prevSideById = buildPrevCycleMap(allSideCycles);

  var authorizedCycles = allSideCycles.filter(function (c) {
    if (isStrictEmployee) {
      // Strict personal view: ignore client-supplied employeeFilter and match authenticated email
      return String(c.Employee_Email || '').trim().toLowerCase() === roleCtx.email;
    }
    if (selectedFilter && selectedFilter !== 'ALL') {
      return String(c.Assigned_To).trim() === selectedFilter;
    }
    return true;
  });

  var actionableCycles = [];
  var awaitingReview = [];
  var upcomingCycles = [];

  authorizedCycles.forEach(function (c) {
    var cls = classifyCycleForDashboard(c, nowEmpSide, prevSideById[c.Cycle_ID]);
    if (cls === 'OVERDUE' || cls === 'DUE_TODAY' || cls === 'PENDING') {
      actionableCycles.push({ cycle: c, cls: cls });
    } else if (cls === 'EVIDENCE_PENDING') {
      awaitingReview.push(c);
    } else if (cls === 'UPCOMING') {
      upcomingCycles.push(c);
    }
  });

  // Sort Overdue/Rejected first, then Due Today / Pending chronologically
  var clsRank = { OVERDUE: 0, DUE_TODAY: 1, PENDING: 2 };
  actionableCycles.sort(function (a, b) {
    var rA = clsRank[a.cls] !== undefined ? clsRank[a.cls] : 9;
    var rB = clsRank[b.cls] !== undefined ? clsRank[b.cls] : 9;
    if (rA !== rB) return rA - rB;
    return normalizeDateString(a.cycle.Due_Date).localeCompare(normalizeDateString(b.cycle.Due_Date));
  });
  upcomingCycles.sort(function (a, b) {
    return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
  });

  var nowSide = getNow(config);
  return {
    isDemo: !!isDemo,
    role: roleCtx.role,
    actorEmail: roleCtx.email || '',
    selectedFilter: String(selectedFilter || 'ALL'),
    employees: employees.map(function (e) { return String(e || ''); }),
    cycles: actionableCycles.map(function (item) {
      var c = item.cycle;
      var policy = resolveEffectiveProofRequirement(c, config, nowSide);
      var effProof = policy.effectiveProofType;
      var effCode = c.Verification_Code || (policy.requiresEvidence ? generateVerificationCode(c.Cycle_ID) : '');
      var displayStatus = (item.cls === 'OVERDUE' && String(c.Status || '') === CYCLE_STATUS.PENDING)
        ? CYCLE_STATUS.OVERDUE
        : String(c.Status || '');
      return {
        cycleId: String(c.Cycle_ID || ''),
        taskName: String(c.Task_Name || ''),
        assignedTo: String(c.Assigned_To || ''),
        availableFrom: normalizeDateString(c.Available_From) || normalizeDateString(c.Due_Date),
        dueDate: normalizeDateString(c.Due_Date),
        status: displayStatus,
        classification: String(item.cls || ''),
        originalProofType: String(c.Original_Proof_Type || c.Proof_Type || ''),
        proofType: String(effProof || ''),
        ticketId: String(c.Ticket_ID || ''),
        verificationCode: String(effCode || ''),
        reviewNotes: String(c.Evidence_Review_Notes || '')
      };
    }),
    awaitingReview: awaitingReview.map(function (c) {
      var compAt = (c.Completed_At instanceof Date && !isNaN(c.Completed_At.getTime()))
        ? formatTimestampIST(c.Completed_At)
        : String(c.Completed_At || '');
      return {
        cycleId: String(c.Cycle_ID || ''),
        taskName: String(c.Task_Name || ''),
        assignedTo: String(c.Assigned_To || ''),
        dueDate: normalizeDateString(c.Due_Date),
        status: String(c.Status || ''),
        ticketId: String(c.Ticket_ID || ''),
        evidenceUrl: String(c.Evidence_URL || ''),
        completedAt: compAt
      };
    }),
    upcomingCycles: upcomingCycles.map(function (c) {
      return {
        cycleId: String(c.Cycle_ID || ''),
        taskName: String(c.Task_Name || ''),
        assignedTo: String(c.Assigned_To || ''),
        availableFrom: normalizeDateString(c.Available_From) || normalizeDateString(c.Due_Date),
        dueDate: normalizeDateString(c.Due_Date),
        status: 'UPCOMING',
        proofType: String(c.Proof_Type || '')
      };
    })
  };
}

if (typeof module !== 'undefined') {
  module.exports = {
    EMP_DASH: EMP_DASH,
    EMP_DASH_HEADERS: EMP_DASH_HEADERS,
    refreshEmployeeDashboard: refreshEmployeeDashboard,
    getEmployeeSidebarData: getEmployeeSidebarData,
    getEmployeeSidebarDataInternal_: getEmployeeSidebarDataInternal_
  };
}
