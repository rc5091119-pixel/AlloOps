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

  var todayStr = formatDateIST(getNow(config));

  var actionable = filteredCycles.filter(function (c) {
    var cls = classifyCycleForDashboard(c, todayStr);
    return cls === 'OVERDUE' || cls === 'DUE_TODAY';
  }).sort(function (a, b) {
    return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
  });

  var upcoming = filteredCycles.filter(function (c) {
    return classifyCycleForDashboard(c, todayStr) === 'UPCOMING';
  }).sort(function (a, b) {
    return normalizeDateString(a.Due_Date).localeCompare(normalizeDateString(b.Due_Date));
  });

  var history = filteredCycles.filter(function (c) {
    var cls = classifyCycleForDashboard(c, todayStr);
    return cls === 'COMPLETED' || cls === 'EVIDENCE_PENDING';
  }).sort(function (a, b) {
    return String(b.Updated_At || b.Due_Date).localeCompare(String(a.Updated_At || a.Due_Date));
  }).slice(0, 20);

  // Clear previous content cleanly
  var lastRow = Math.max(sheet.getLastRow(), 30);
  sheet.getRange(1, 1, lastRow, EMP_DASH_HEADERS.length).clearContent();
  sheet.getRange(1, 1, lastRow, EMP_DASH_HEADERS.length).clearDataValidations();

  // Banner
  sheet.getRange('A1').setValue('AlloOps — Employee Task Operating Dashboard');
  sheet.getRange('A2').setValue('Filter by Employee:');
  sheet.getRange(EMP_DASH.FILTER_CELL).setValue(selectedEmployee);
  sheet.getRange('D2').setValue('Mode:');
  sheet.getRange('E2').setValue(isDemo ? 'DEMO' : 'LIVE');
  sheet.getRange('A3').setValue(
    'Instructions: Enter Ticket ID in Col H (Portal Tasks) or check Col I (Self-Confirmation Daily Tasks). For Screenshot Evidence upload, use menu AlloOps > Employee Action Sidebar.'
  );

  // Active table header
  sheet.getRange(EMP_DASH.HEADER_ROW, 1, 1, EMP_DASH_HEADERS.length).setValues([EMP_DASH_HEADERS]);

  var now = getNow(config);
  if (actionable.length > 0) {
    var rows = actionable.map(function (c) {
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
    sheet.getRange(EMP_DASH.DATA_START_ROW, 1, rows.length, EMP_DASH_HEADERS.length).setValues(rows);

    // Insert checkboxes only when effective proof is SELF_CONFIRMATION
    if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.newDataValidation) {
      for (var r = 0; r < actionable.length; r++) {
        var rowPolicy = resolveEffectiveProofRequirement(actionable[r], config, now);
        if (rowPolicy.effectiveProofType === PROOF_TYPE.SELF_CONFIRMATION) {
          try {
            sheet.getRange(EMP_DASH.DATA_START_ROW + r, EMP_DASH.COL_DAILY_CONFIRM).insertCheckboxes();
          } catch (e) {}
        } else {
          sheet.getRange(EMP_DASH.DATA_START_ROW + r, EMP_DASH.COL_DAILY_CONFIRM).setValue('');
        }
      }
    }
  } else {
    sheet.getRange(EMP_DASH.DATA_START_ROW, 1).setValue('No pending or overdue tasks for this filter.');
  }

  // Upcoming Scheduled Cycles section (future deadlines, read-only)
  var upcomingTitleRow = EMP_DASH.DATA_START_ROW + Math.max(actionable.length, 1) + 2;
  sheet.getRange(upcomingTitleRow, 1).setValue('Upcoming Scheduled Cycles (Future Deadlines — Read-Only)');
  var upcomingHeaderRow = upcomingTitleRow + 1;
  var upcomingHeaders = ['Cycle_ID', 'Task_Name', 'Assigned_To', 'Recurrence', 'Due_Date', 'Status', 'Required_Proof'];
  sheet.getRange(upcomingHeaderRow, 1, 1, upcomingHeaders.length).setValues([upcomingHeaders]);

  if (upcoming.length > 0) {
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
        normalizeDateString(c.Due_Date),
        'UPCOMING (' + c.Status + ')',
        c.Proof_Type
      ];
    });
    sheet.getRange(upcomingHeaderRow + 1, 1, upRows.length, upcomingHeaders.length).setValues(upRows);
  } else {
    sheet.getRange(upcomingHeaderRow + 1, 1).setValue('No upcoming future cycles scheduled.');
  }

  // History section
  var historyTitleRow = upcomingHeaderRow + 1 + Math.max(upcoming.length, 1) + 2;
  sheet.getRange(historyTitleRow, 1).setValue('Recent Completed & Submitted History (Read-Only)');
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
  }

  formatEmployeeDashboard_(sheet, employeeNames, actionable.length, upcomingTitleRow, upcomingHeaderRow, historyTitleRow, histHeaderRow);
}

function formatEmployeeDashboard_(sheet, employeeNames, actionableCount, upcomingTitleRow, upcomingHeaderRow, historyTitleRow, histHeaderRow) {
  try {
    sheet.getRange('A1:K1').setBackground(COLORS.HEADER_BG).setFontColor(COLORS.HEADER_FG).setFontWeight('bold').setFontSize(13);
    sheet.getRange('A2:E2').setBackground(COLORS.SUBHEADER_BG).setFontWeight('bold');
    sheet.getRange('A3:K3').setBackground(COLORS.MUTED_BG).setFontStyle('italic');
    if (sheet.getRange('A3').setWrap) sheet.getRange('A3').setWrap(true);

    sheet.getRange(EMP_DASH.HEADER_ROW, 1, 1, EMP_DASH_HEADERS.length)
      .setBackground(COLORS.HEADER_BG)
      .setFontColor(COLORS.HEADER_FG)
      .setFontWeight('bold');

    sheet.getRange(upcomingTitleRow, 1).setFontWeight('bold').setFontSize(11);
    sheet.getRange(upcomingHeaderRow, 1, 1, 7)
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

      if (actionableCount > 0) {
        var statusRange = sheet.getRange(EMP_DASH.DATA_START_ROW, EMP_DASH.COL_STATUS, actionableCount, 1);
        var rules = [
          SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CYCLE_STATUS.PENDING).setBackground(COLORS.PENDING_BG).setFontColor(COLORS.PENDING_FG).setRanges([statusRange]).build(),
          SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CYCLE_STATUS.OVERDUE).setBackground(COLORS.OVERDUE_BG).setFontColor(COLORS.OVERDUE_FG).setRanges([statusRange]).build(),
          SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CYCLE_STATUS.EVIDENCE_REJECTED).setBackground(COLORS.EVIDENCE_REJECTED_BG).setFontColor(COLORS.EVIDENCE_REJECTED_FG).setRanges([statusRange]).build()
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
  if (roleCtx.isAuthenticated && !roleCtx.isManager) {
    employees = roleCtx.assignedEmployeeNames.slice();
  } else {
    var tasks = readSheetObjects(tmSheet);
    var seen = {};
    tasks.forEach(function (t) {
      if (t.Assigned_To && !seen[t.Assigned_To]) {
        seen[t.Assigned_To] = true;
        employees.push(t.Assigned_To);
      }
    });
  }

  var todayStr = formatDateIST(getNow(config));
  var cycles = readSheetObjects(tcSheet).filter(function (c) {
    var demoMatch = (String(c.Is_Demo).toUpperCase() === 'TRUE') === isDemo;
    if (!demoMatch) return false;
    var cls = classifyCycleForDashboard(c, todayStr);
    if (cls !== 'OVERDUE' && cls !== 'DUE_TODAY') return false;

    if (roleCtx.isAuthenticated && !roleCtx.isManager) {
      // Strict personal view: ignore client-supplied employeeFilter for other employees
      return String(c.Employee_Email || '').trim().toLowerCase() === roleCtx.email;
    }
    if (employeeFilter && employeeFilter !== 'ALL') {
      return String(c.Assigned_To).trim() === String(employeeFilter).trim();
    }
    return true;
  });

  var nowSide = getNow(config);
  return {
    isDemo: !!isDemo,
    role: roleCtx.role,
    actorEmail: roleCtx.email || '',
    employees: employees.map(function (e) { return String(e || ''); }),
    cycles: cycles.map(function (c) {
      var policy = resolveEffectiveProofRequirement(c, config, nowSide);
      var effProof = policy.effectiveProofType;
      var effCode = c.Verification_Code || (policy.requiresEvidence ? generateVerificationCode(c.Cycle_ID) : '');
      return {
        cycleId: String(c.Cycle_ID || ''),
        taskName: String(c.Task_Name || ''),
        assignedTo: String(c.Assigned_To || ''),
        dueDate: normalizeDateString(c.Due_Date),
        status: String(c.Status || ''),
        proofType: String(effProof || ''),
        ticketId: String(c.Ticket_ID || ''),
        verificationCode: String(effCode || ''),
        reviewNotes: String(c.Evidence_Review_Notes || '')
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
