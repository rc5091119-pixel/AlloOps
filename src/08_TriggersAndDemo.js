/**
 * AlloOps — Custom Menu, Inline Edit Handler, Time-Driven Triggers, & Demonstration Mode
 */

/**
 * Computes which AlloOps menu capabilities are visible for the given actor.
 * Never treats an unknown/unauthenticated user as a manager.
 */
function buildRoleMenuDescriptor(actorEmail, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var roleCtx = getUserRoleContext(actorEmail, ss);
  var evalActive = (typeof isEvaluatorMenuVisible_ === 'function')
    ? isEvaluatorMenuVisible_(ss)
    : ((typeof isEvaluatorModeActive_ === 'function') && isEvaluatorModeActive_(ss));
  if (roleCtx.isManager) {
    return {
      role: roleCtx.role,
      showEmployeeSidebar: true,
      showManagerSidebar: true,
      showAdminMenu: true,
      showDemoMenu: true,
      showEmployeeRefreshOnly: false,
      showEvaluatorWizard: evalActive
    };
  }
  if (roleCtx.role === 'EMPLOYEE') {
    return {
      role: 'EMPLOYEE',
      showEmployeeSidebar: true,
      showManagerSidebar: false,
      showAdminMenu: false,
      showDemoMenu: false,
      showEmployeeRefreshOnly: true,
      showEvaluatorWizard: evalActive
    };
  }
  return {
    role: roleCtx.role,
    showEmployeeSidebar: true,
    showManagerSidebar: false,
    showAdminMenu: false,
    showDemoMenu: false,
    showEmployeeRefreshOnly: false,
    showEvaluatorWizard: evalActive
  };
}

function onOpen() {
  rebuildAlloOpsMenu_(getSpreadsheet());
}

/**
 * Builds or rebuilds the AlloOps custom menu using the current execution context's
 * authenticated identity. Safe to call from simple onOpen() as well as authenticated
 * menu actions (Check My Access, Refresh My Access, Evaluator Setup Wizard).
 */
function rebuildAlloOpsMenu_(ssOverride) {
  if (typeof SpreadsheetApp === 'undefined' || !SpreadsheetApp.getUi) return null;
  var ui = SpreadsheetApp.getUi();
  var ss = getSpreadsheet(ssOverride);
  var root = ui.createMenu('AlloOps');

  try {
    var desc = buildRoleMenuDescriptor(getCurrentActorEmail(), ss);

    if (desc.showEmployeeSidebar) {
      root.addItem('Open Employee Action Sidebar', 'showEmployeeSidebar');
    }
    if (desc.showManagerSidebar) {
      root.addItem('Open Manager Review Sidebar', 'showManagerSidebar');
    }

    if (desc.showEmployeeRefreshOnly) {
      root.addItem('Refresh My Task View', 'menuRefreshEmployeeDashboard');
      if (desc.showEvaluatorWizard) {
        root.addSeparator()
          .addItem('Refresh My Access', 'menuRefreshMyAccess')
          .addItem('Open Evaluator Setup Wizard', 'showEvaluatorWizard');
      }
      root.addToUi();
      return desc;
    }

    if (!desc.showManagerSidebar) {
      root.addItem('Check My Access', 'menuCheckMyAccess');
      if (desc.showEvaluatorWizard) {
        root.addSeparator()
          .addItem('Refresh My Access', 'menuRefreshMyAccess')
          .addItem('Open Evaluator Setup Wizard', 'showEvaluatorWizard');
      }
      root.addToUi();
      return desc;
    }

    var demoMenu = ui.createMenu('Demo & Testing')
      .addItem('Enable Demo Mode (Dry-Run)', 'menuEnableDemoMode')
      .addItem('Seed Demo Scenario', 'menuSeedDemoScenario')
      .addItem('Simulate +65 Min (Trigger Escalation)', 'menuAdvanceDemoTime65Min')
      .addItem('Reset Demo Data', 'menuResetDemoData')
      .addSeparator()
      .addItem('Disable Demo Mode (Return to LIVE)', 'menuDisableDemoMode')
      .addSeparator()
      .addItem('Run Test Batch 1 (Tests 1-2: Recurrence & Ticket)', 'menuRunLiveTestBatch1')
      .addItem('Run Test Batch 2 (Test 3: Daily Task)', 'menuRunLiveTestBatch2')
      .addItem('Run Test Batch 3 (Tests 4-5: Alert & Ack)', 'menuRunLiveTestBatch3')
      .addItem('Run Test Batch 4 (Tests 6-8: Escalation & Dedupe)', 'menuRunLiveTestBatch4')
      .addItem('Resume Remaining Test Batches', 'menuRunLiveTests')
      .addItem('View Consolidated Test Report', 'menuViewLiveTestReport')
      .addItem('Clear Saved Test Results', 'menuClearLiveTestResults')
      .addItem('Recover Interrupted Test State', 'menuRecoverLiveTestState');

    var adminMenu = ui.createMenu('Admin & Setup')
      .addItem('Run setupSystem() (Idempotent)', 'menuSetupSystem')
      .addItem('Migrate Missing Configuration', 'menuMigrateConfig')
      .addItem('Install Time-Driven Triggers', 'menuInstallTriggers')
      .addItem('Remove AlloOps Triggers', 'menuRemoveTriggers')
      .addItem('Sync Employee Assignments', 'menuSyncEmployeeAssignments')
      .addItem('Sync Proof Type Changes', 'menuSyncProofTypeChanges')
      .addItem('Sync Recurrence Changes', 'menuSyncRecurrenceChanges')
      .addItem('Inspect Deadlines (Dry-Run)', 'menuInspectDeadlines')
      .addItem('Repair Eligible Pending Deadlines', 'menuRepairDeadlines')
      .addSeparator()
      .addItem('Set Daily Mode: SELF_CONFIRMATION', 'menuSetDailySelfConfirm')
      .addItem('Set Daily Mode: EVIDENCE_REQUIRED', 'menuSetDailyEvidence');

    root
      .addSeparator()
      .addItem('Refresh Dashboards', 'menuRefreshDashboards')
      .addItem('Run SLA Monitor Now', 'menuRunSLAMonitor')
      .addItem('Generate Recurring Cycles', 'menuGenerateCycles')
      .addSeparator()
      .addSubMenu(demoMenu)
      .addSubMenu(adminMenu);

    if (desc.showEvaluatorWizard) {
      root.addSeparator()
        .addItem('Refresh My Access', 'menuRefreshMyAccess')
        .addItem('Open Evaluator Setup Wizard', 'showEvaluatorWizard');
    }
    root.addToUi();
    return desc;
  } catch (e) {
    var fallbackMenu = ui.createMenu('AlloOps')
      .addItem('Open Employee Action Sidebar', 'showEmployeeSidebar')
      .addItem('Check My Access', 'menuCheckMyAccess');
    if ((typeof isEvaluatorMenuVisible_ === 'function') && isEvaluatorMenuVisible_(ss)) {
      fallbackMenu.addSeparator()
        .addItem('Refresh My Access', 'menuRefreshMyAccess')
        .addItem('Open Evaluator Setup Wizard', 'showEvaluatorWizard');
    }
    fallbackMenu.addToUi();
    return null;
  }
}

function showEvaluatorWizard() {
  var ss = getSpreadsheet();
  assertEvaluatorWizardAuthorized_(ss, getCurrentActorEmail());
  var html = HtmlService.createHtmlOutputFromFile('EvaluatorWizard')
    .setTitle('AlloOps — Evaluator Setup Wizard')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showEmployeeSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('EmployeeSidebar')
    .setTitle('AlloOps — Employee Action')
    .setWidth(360);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showManagerSidebar() {
  var ss = getSpreadsheet();
  var config = loadConfig(ss);
  assertManagerAuthorized_(ss, 'MANAGER_SIDEBAR', getCurrentActorEmail(), config);
  var html = HtmlService.createHtmlOutputFromFile('ManagerSidebar')
    .setTitle('AlloOps — Manager Review')
    .setWidth(380);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Simple onEdit trigger for single-point inline completion on Employee_Dashboard.
 */
function onEdit(e) {
  handleSheetEdit(e);
}

function handleSheetEdit(e, ssOverride) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (!sheet) return;

  var ss = ssOverride || sheet.getParent();
  var row = e.range.getRow();
  var col = e.range.getColumn();

  // Configuration sheet protection & policy audit (Config_Value = col 2)
  if (sheet.getName() === SHEETS.CONFIGURATION) {
    var cfgStartRow = e.range.getRow();
    var cfgEndRow = e.range.getLastRow ? e.range.getLastRow() : cfgStartRow;
    var cfgStartCol = e.range.getColumn();
    var cfgEndCol = e.range.getLastColumn ? e.range.getLastColumn() : cfgStartCol;
    if (cfgEndRow < 2) return;
    if (cfgStartRow < 2) cfgStartRow = 2;

    var cfgSnapshot = loadConfig(ss);
    var trustedAuthCfg = getTrustedAuthConfig_(ss, cfgSnapshot);
    var cfgActor = getCurrentActorEmail();
    var singleCell = (cfgStartRow === cfgEndRow && cfgStartCol === cfgEndCol);
    var primaryKey = String(sheet.getRange(cfgStartRow, 1).getValue() || '').trim();

    // If ScriptProperties wasn't initialized yet and this is a single-cell edit with oldValue,
    // use oldValue as the pre-edit auth baseline so self-promotion is still blocked.
    if (!getScriptProp_('ALLOOPS_TRUSTED_AUTH_STATE') && singleCell && cfgStartCol === 2 && e.oldValue !== undefined) {
      if (primaryKey === 'MANAGER_EMAIL' || primaryKey === 'LEADERSHIP_EMAILS' || primaryKey === 'ALLOW_UNAUTHENTICATED_EDIT_FALLBACK') {
        trustedAuthCfg[primaryKey] = String(e.oldValue);
      }
    }

    var boolConfigKeys = {
      REQUIRE_EVIDENCE_ON_OVERDUE: true,
      DRY_RUN_MODE: true,
      DEMO_MODE: true,
      ALLOW_UNAUTHENTICATED_EDIT_FALLBACK: true
    };
    var protectedAuthKeys = {
      MANAGER_EMAIL: true,
      LEADERSHIP_EMAILS: true,
      ALLOW_UNAUTHENTICATED_EDIT_FALLBACK: true
    };

    try {
      assertManagerAuthorized_(ss, 'CONFIGURATION:' + (primaryKey || 'MULTI'), cfgActor, trustedAuthCfg);

      var needsDashboardRefresh = false;
      var touchedAuthKey = false;

      for (var r = cfgStartRow; r <= cfgEndRow; r++) {
        var k = String(sheet.getRange(r, 1).getValue() || '').trim();
        if (!k) continue;
        // Prevent renaming Config_Key (col 1) for protected auth keys
        if (cfgStartCol === 1 && protectedAuthKeys[k]) {
          throw new Error('Cannot rename protected configuration key: ' + k);
        }
        if (cfgStartCol <= 2 && cfgEndCol >= 2) {
          var cellRange = sheet.getRange(r, 2);
          var rawCellVal = cellRange.getValue();
          if (boolConfigKeys[k]) {
            var normBool = normalizeBooleanConfigString(rawCellVal);
            if (normBool === null) {
              throw new Error(k + ' must be TRUE or FALSE.');
            }
            cellRange.setNumberFormat('@');
            cellRange.setValue(normBool);
            appendAuditLog(
              ss,
              cfgActor,
              'CONFIG_POLICY_CHANGED',
              'CONFIGURATION',
              k,
              { oldValue: (singleCell && e.oldValue !== undefined) ? String(e.oldValue) : '', newValue: normBool },
              parseBooleanConfig(cfgSnapshot.DEMO_MODE, false),
              trustedAuthCfg
            );
            if (k === 'REQUIRE_EVIDENCE_ON_OVERDUE' || k === 'DEMO_MODE') {
              needsDashboardRefresh = true;
            }
          } else if (k === 'MANAGER_EMAIL') {
            var mgrEmail = String(rawCellVal || '').trim();
            if (!isValidEmail(mgrEmail)) {
              throw new Error('MANAGER_EMAIL must be a valid email address.');
            }
            appendAuditLog(
              ss,
              cfgActor,
              'CONFIG_AUTH_CHANGED',
              'CONFIGURATION',
              k,
              { oldValue: trustedAuthCfg.MANAGER_EMAIL || '', newValue: mgrEmail },
              parseBooleanConfig(cfgSnapshot.DEMO_MODE, false),
              trustedAuthCfg
            );
          } else if (k === 'LEADERSHIP_EMAILS') {
            var rawLead = String(rawCellVal || '').trim();
            if (rawLead && parseEmailList(rawLead).length === 0) {
              throw new Error('LEADERSHIP_EMAILS must contain valid comma-separated email addresses.');
            }
            appendAuditLog(
              ss,
              cfgActor,
              'CONFIG_AUTH_CHANGED',
              'CONFIGURATION',
              k,
              { oldValue: trustedAuthCfg.LEADERSHIP_EMAILS || '', newValue: rawLead },
              parseBooleanConfig(cfgSnapshot.DEMO_MODE, false),
              trustedAuthCfg
            );
          }
          if (protectedAuthKeys[k]) {
            touchedAuthKey = true;
          }
        }
      }

      if (touchedAuthKey) {
        syncTrustedAuthState_(ss);
      }
      if (needsDashboardRefresh) {
        refreshEmployeeDashboard(ss);
        refreshManagerDashboard(ss);
      }
    } catch (cfgErr) {
      if (singleCell && e.oldValue !== undefined) {
        e.range.setValue(e.oldValue);
      } else {
        // Multi-cell paste or missing oldValue: restore protected auth keys from trustedAuthCfg and clear pasted values
        if (e.range && e.range.clearContent && cfgStartCol === 2) {
          e.range.clearContent();
        }
        setConfigValue(ss, 'MANAGER_EMAIL', trustedAuthCfg.MANAGER_EMAIL || '');
        setConfigValue(ss, 'LEADERSHIP_EMAILS', trustedAuthCfg.LEADERSHIP_EMAILS || '');
        setConfigValue(
          ss,
          'ALLOW_UNAUTHENTICATED_EDIT_FALLBACK',
          normalizeBooleanConfigString(trustedAuthCfg.ALLOW_UNAUTHENTICATED_EDIT_FALLBACK) || 'FALSE'
        );
      }
      toastSafe_(ss, cfgErr.message || String(cfgErr), 'AlloOps Configuration Reverted');
    }
    return;
  }

  // Task_Master protection, timestamp management & sync: only authorized managers/admins may edit Task_Master
  if (sheet.getName() === SHEETS.TASK_MASTER) {
    var startRow = e.range.getRow();
    var endRow = e.range.getLastRow ? e.range.getLastRow() : startRow;
    if (endRow < 2) return;
    if (startRow < 2) startRow = 2;

    var startCol = e.range.getColumn();
    var endCol = e.range.getLastColumn ? e.range.getLastColumn() : startCol;
    var tmCfg = loadConfig(ss);
    var tmActor = getCurrentActorEmail();

    try {
      assertManagerAuthorized_(ss, 'TASK_MASTER_EDIT', tmActor, tmCfg);

      // Protect system-managed Created_At (col 13) and Updated_At (col 14)
      if (startCol >= 13 && endCol <= 14) {
        if (startRow === endRow && startCol === endCol) {
          e.range.setValue(e.oldValue !== undefined ? e.oldValue : '');
        }
        appendAuditLog(
          ss,
          tmActor,
          'MANUAL_TIMESTAMP_EDIT_BLOCKED',
          'TASK_MASTER',
          'ROW_' + startRow,
          { startCol: startCol, endCol: endCol },
          String(tmCfg.DEMO_MODE).toUpperCase() === 'TRUE',
          tmCfg
        );
        toastSafe_(ss, 'Created_At and Updated_At are system-managed and cannot be edited manually.', 'AlloOps Timestamp Protected');
        return;
      }

      // Skip unchanged single-cell edits
      if (startRow === endRow && startCol === endCol && e.oldValue !== undefined && e.value !== undefined && String(e.value) === String(e.oldValue)) {
        return;
      }

      // Only columns 1..12, 15 (Initial_Due_Date), and 16 (Action_Window_Days) are editable task attributes
      if (startCol > 12 && !(startCol <= 16 && endCol >= 15)) return;

      // Validate Initial_Due_Date (col 15) if edited
      if (startCol <= 15 && endCol >= 15) {
        for (var vr = startRow; vr <= endRow; vr++) {
          var rawInitDue = sheet.getRange(vr, 15).getValue();
          if (rawInitDue !== '' && rawInitDue !== null && rawInitDue !== undefined) {
            var normInitDue = normalizeDateString(rawInitDue);
            if (!/^\d{4}-\d{2}-\d{2}$/.test(normInitDue)) {
              throw new Error('Invalid Initial_Due_Date "' + rawInitDue + '". Expected YYYY-MM-DD date.');
            }
          }
        }
      }

      // Validate Action_Window_Days (col 16) if edited
      if (startCol <= 16 && endCol >= 16) {
        for (var wr = startRow; wr <= endRow; wr++) {
          var rawWin = sheet.getRange(wr, 16).getValue();
          if (rawWin !== '' && rawWin !== null && rawWin !== undefined) {
            var winInt = parseInt(rawWin, 10);
            if (isNaN(winInt) || winInt < 1 || String(rawWin).trim() !== String(winInt)) {
              throw new Error('Invalid Action_Window_Days "' + rawWin + '". Must be a positive integer >= 1.');
            }
          }
        }
      }

      var realNowStr = formatTimestampIST(new Date());
      var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
      var allCycles = tcSheet ? readSheetObjects(tcSheet) : [];
      var cyclesExistByTask = {};
      allCycles.forEach(function (c) {
        if (c.Task_ID) cyclesExistByTask[String(c.Task_ID).trim()] = true;
      });

      var isDemoFlag = String(tmCfg.DEMO_MODE).toUpperCase() === 'TRUE';
      for (var r = startRow; r <= endRow; r++) {
        var taskId = String(sheet.getRange(r, 1).getValue() || '').trim();
        var taskName = String(sheet.getRange(r, 2).getValue() || '').trim();
        if (!taskId || !taskName) continue;

        var curCreated = sheet.getRange(r, 13).getValue();
        var curUpdated = sheet.getRange(r, 14).getValue();

        // Populate Created_At only for genuinely new tasks (no Created_At, no Updated_At, no prior cycles)
        if (!curCreated && !curUpdated && !cyclesExistByTask[taskId]) {
          sheet.getRange(r, 13).setValue(realNowStr);
        }
        // Always update Updated_At using actual Asia/Kolkata system time
        sheet.getRange(r, 14).setValue(realNowStr);

        appendAuditLog(
          ss,
          tmActor,
          'TASK_MASTER_UPDATED',
          'TASK',
          taskId,
          { row: r, startCol: startCol, endCol: endCol },
          isDemoFlag,
          tmCfg
        );

        if (startCol <= 4 && endCol >= 3) {
          var syncRes = withScriptLock(function () {
            return syncEmployeeAssignmentsInternal_(tmActor, ss, taskId);
          });
          toastSafe_(ss, 'Synced ' + syncRes.syncedCount + ' cycle(s) for ' + taskId + '.', 'AlloOps Assignment Sync');
        }
        if (startCol <= 8 && endCol >= 8) {
          var proofSync = withScriptLock(function () {
            return syncProofTypeChangesInternal_(tmActor, ss, taskId);
          });
          toastSafe_(ss, 'Synced Proof_Type on ' + proofSync.syncedCount + ' pending cycle(s) for ' + taskId + '.', 'AlloOps Proof Type Sync');
        }
        if ((startCol <= 7 && endCol >= 5) || (startCol <= 10 && endCol >= 10) || (startCol <= 16 && endCol >= 15)) {
          var recSync = withScriptLock(function () {
            return syncRecurrenceConfigChangesInternal_(tmActor, ss, taskId);
          });
          if (recSync.reconciledCount > 0) {
            toastSafe_(ss, 'Reconciled ' + recSync.reconciledCount + ' upcoming cycle(s) for ' + taskId + '.', 'AlloOps Recurrence Sync');
          }
        }
      }
    } catch (tmErr) {
      if (startRow === endRow && startCol === endCol) {
        if (e.oldValue !== undefined) {
          e.range.setValue(e.oldValue);
        } else {
          e.range.setValue('');
        }
      }
      toastSafe_(ss, tmErr.message || String(tmErr), 'AlloOps Task_Master Reverted');
    }
    return;
  }

  if (sheet.getName() !== SHEETS.EMPLOYEE_DASHBOARD) return;

  // Shared dashboard filter dropdown (Manager-only; employees use Employee Action Sidebar)
  if (row === 2 && col === 2) {
    var filterConfig = loadConfig(ss);
    var filterActor = getCurrentActorEmail();
    try {
      assertManagerAuthorized_(ss, 'EMPLOYEE_DASHBOARD_FILTER', filterActor, filterConfig);
      refreshEmployeeDashboard(ss);
    } catch (filterErr) {
      var prevFilter = (e && e.oldValue !== undefined && e.oldValue !== null && String(e.oldValue).trim() !== '')
        ? String(e.oldValue)
        : 'ALL';
      if (e && e.range && e.range.setValue) {
        e.range.setValue(prevFilter);
      }
      toastSafe_(
        ss,
        'Shared Employee_Dashboard filter is restricted to Managers. Use AlloOps > Employee Action Sidebar for your personal task view.',
        'AlloOps Filter Restricted'
      );
    }
    return;
  }

  // Active task rows start at row 6
  if (row < EMP_DASH.DATA_START_ROW) return;
  if (col !== EMP_DASH.COL_TICKET_INPUT && col !== EMP_DASH.COL_DAILY_CONFIRM) return;

  var cycleId = String(sheet.getRange(row, EMP_DASH.COL_CYCLE_ID).getValue() || '').trim();
  if (!cycleId || cycleId.indexOf('No pending') === 0) return;

  try {
    if (col === EMP_DASH.COL_TICKET_INPUT) {
      var ticketVal = String(e.range.getValue() || '').trim();
      if (!ticketVal) return;
      withScriptLock(function () {
        return submitTicketCompletionInternal_(cycleId, ticketVal, getCurrentActorEmail(), ss);
      });
      toastSafe_(ss, 'Ticket ' + ticketVal + ' recorded for ' + cycleId + '.', 'AlloOps Success');
    } else if (col === EMP_DASH.COL_DAILY_CONFIRM) {
      var checked = e.range.getValue();
      if (checked !== true) return;
      withScriptLock(function () {
        return submitDailySelfConfirmationInternal_(cycleId, getCurrentActorEmail(), ss);
      });
      toastSafe_(ss, 'Daily task confirmed for ' + cycleId + '.', 'AlloOps Success');
    }
  } catch (err) {
    // Revert invalid input and notify user
    if (col === EMP_DASH.COL_DAILY_CONFIRM) {
      e.range.setValue(false);
    } else {
      e.range.setValue('');
    }
    toastSafe_(ss, err.message || String(err), 'AlloOps Validation Error');
  }
}

function toastSafe_(ss, msg, title) {
  try {
    if (ss && ss.toast) ss.toast(msg, title || 'AlloOps', 6);
  } catch (e) {}
}

/**
 * Dedicated time-driven trigger wrapper for SLA monitoring.
 * Ignores the GAS trigger event object `e` and resolves the bound spreadsheet explicitly.
 */
function scheduledRunSLAMonitor(e) {
  return runSLAMonitor(getSpreadsheet());
}

/**
 * Dedicated time-driven trigger wrapper for daily cycle generation.
 * Ignores the GAS trigger event object `e` and resolves the bound spreadsheet explicitly.
 */
function scheduledGenerateCycles(e) {
  return withScriptLock(function () {
    return generateCyclesForAllTasksInternal_(getSpreadsheet());
  });
}

/**
 * Installs idempotent time-driven triggers for SLA monitoring (15 min) and cycle generation (daily).
 */
function installTriggers() {
  var ss = getSpreadsheet();
  assertManagerAuthorized_(ss, 'INSTALL_TRIGGERS', getCurrentActorEmail(), getTrustedAuthConfig_(ss));
  if (typeof ScriptApp === 'undefined') return { ok: false, message: 'ScriptApp unavailable' };
  removeTriggers();

  ScriptApp.newTrigger('scheduledRunSLAMonitor')
    .timeBased()
    .everyMinutes(15)
    .create();

  ScriptApp.newTrigger('scheduledGenerateCycles')
    .timeBased()
    .atHour(8)
    .nearMinute(30)
    .everyDays(1)
    .inTimezone('Asia/Kolkata')
    .create();

  return { ok: true, message: 'Installed 15-minute scheduledRunSLAMonitor and daily 08:30 IST scheduledGenerateCycles triggers.' };
}

function removeTriggers() {
  if (typeof ScriptApp === 'undefined') return { ok: false };
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (t) {
    var fn = t.getHandlerFunction();
    if (
      fn === 'scheduledRunSLAMonitor' ||
      fn === 'scheduledGenerateCycles' ||
      fn === 'runSLAMonitor' ||
      fn === 'generateCyclesForAllTasks'
    ) {
      ScriptApp.deleteTrigger(t);
    }
  });
  return { ok: true };
}

/**
 * Switches daily task completion mode between SELF_CONFIRMATION and EVIDENCE_REQUIRED.
 */
function setDailyCompletionMethod(method, ssOverride) {
  return withScriptLock(function () {
    var ss = getSpreadsheet(ssOverride);
    assertManagerAuthorized_(ss, 'SET_DAILY_COMPLETION_METHOD', getCurrentActorEmail(), getTrustedAuthConfig_(ss));
    var clean = String(method || '').trim().toUpperCase();
    if (clean !== PROOF_TYPE.SELF_CONFIRMATION && clean !== PROOF_TYPE.EVIDENCE_REQUIRED) {
      throw new Error('Invalid daily completion method: ' + clean);
    }
    setConfigValue(ss, 'DAILY_COMPLETION_METHOD', clean);

    var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
    var tasks = readSheetObjects(tmSheet);
    var nowStr = formatTimestampIST(new Date());
    tasks.forEach(function (t) {
      if (String(t.Recurrence_Type).toUpperCase() === RECURRENCE_TYPE.WORKING_DAILY) {
        t.Proof_Type = clean;
        t.Updated_At = nowStr;
        writeSheetRowByIndex(tmSheet, HEADERS.TASK_MASTER, t._rowIndex, t);
      }
    });

    // Update open PENDING cycles for WORKING_DAILY tasks so reviewers can test immediately
    var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
    var cycles = readSheetObjects(tcSheet);
    cycles.forEach(function (c) {
      if (c.Task_ID === 'TASK-001' && c.Status === CYCLE_STATUS.PENDING) {
        c.Proof_Type = clean;
        c.Verification_Code = clean === PROOF_TYPE.EVIDENCE_REQUIRED ? generateVerificationCode(c.Cycle_ID) : '';
        c.Evidence_Review_Status = clean === PROOF_TYPE.EVIDENCE_REQUIRED ? EVIDENCE_REVIEW_STATUS.NONE : '';
        c.Updated_At = nowStr;
        writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, c._rowIndex, c);
      }
    });

    refreshEmployeeDashboard(ss);
    refreshManagerDashboard(ss);
    return { ok: true, method: clean };
  });
}

// ==================== DEMONSTRATION MODE ====================

function enableDemoMode(simulatedNowIso, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  assertManagerAuthorized_(ss, 'ENABLE_DEMO_MODE', getCurrentActorEmail(), getTrustedAuthConfig_(ss));
  setConfigValue(ss, 'DEMO_MODE', 'TRUE');
  setConfigValue(ss, 'DRY_RUN_MODE', 'TRUE');
  if (simulatedNowIso) {
    setConfigValue(ss, 'DEMO_SIMULATED_NOW', simulatedNowIso);
  } else {
    var todayStr = formatDateIST(new Date());
    setConfigValue(ss, 'DEMO_SIMULATED_NOW', todayStr + 'T17:15:00+05:30');
  }
  refreshEmployeeDashboard(ss);
  refreshManagerDashboard(ss);
  return loadConfig(ss);
}

function disableDemoMode(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  assertManagerAuthorized_(ss, 'DISABLE_DEMO_MODE', getCurrentActorEmail(), getTrustedAuthConfig_(ss));
  setConfigValue(ss, 'DEMO_MODE', 'FALSE');
  setConfigValue(ss, 'DEMO_SIMULATED_NOW', '');
  refreshEmployeeDashboard(ss);
  refreshManagerDashboard(ss);
  return loadConfig(ss);
}

function seedDemoScenario(ssOverride) {
  return withScriptLock(function () {
    var ss = getSpreadsheet(ssOverride);
    var todayStr = formatDateIST(new Date());
    enableDemoMode(todayStr + 'T16:30:00+05:30', ss);
    var config = loadConfig(ss);

    // Generate clean demo cycles for today (reuses held lock)
    generateCyclesForAllTasksInternal_(ss, { isDemo: true });

    // Also create one overdue demo cycle from previous working day so Manager Dashboard has an immediate overdue item
    var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
    var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
    var tasks = readSheetObjects(tmSheet);
    var taskB = tasks.filter(function (t) { return t.Task_ID === 'TASK-002'; })[0];
    if (taskB) {
      var prevDate = addDaysIST(todayStr, -1);
      var overdueId = generateDeterministicCycleId(taskB.Task_ID, prevDate, true);
      if (!findCycleById_(tcSheet, overdueId)) {
        var overdueCycle = buildCycleObject(taskB, prevDate, config, true);
        appendSheetObject(tcSheet, HEADERS.TASK_CYCLES, overdueCycle);
      }
    }

    runSLAMonitorInternal_(ss);
    return { ok: true, message: 'Demo scenario seeded (isolated with Is_Demo=TRUE and DRY_RUN_MODE=TRUE).' };
  });
}

function resetDemoData(ssOverride) {
  return withScriptLock(function () {
    var ss = getSpreadsheet(ssOverride);
    assertManagerAuthorized_(ss, 'RESET_DEMO_DATA', getCurrentActorEmail(), getTrustedAuthConfig_(ss));
    [SHEETS.TASK_CYCLES, SHEETS.NOTIFICATION_LOG, SHEETS.AUDIT_LOG].forEach(function (sheetName) {
      var sheet = ss.getSheetByName(sheetName);
      if (!sheet || sheet.getLastRow() <= 1) return;
      var values = sheet.getDataRange().getValues();
      var headers = values[0];
      var isDemoIdx = headers.indexOf('Is_Demo');
      if (isDemoIdx === -1) return;

      for (var r = values.length - 1; r >= 1; r--) {
        if (String(values[r][isDemoIdx]).toUpperCase() === 'TRUE') {
          sheet.deleteRow(r + 1);
        }
      }
    });

    setConfigValue(ss, 'DEMO_MODE', 'FALSE');
    setConfigValue(ss, 'DEMO_SIMULATED_NOW', '');

    appendAuditLog(ss, getCurrentActorEmail(), 'DEMO_DATA_RESET', 'SYSTEM', 'DEMO', {}, false);
    refreshEmployeeDashboard(ss);
    refreshManagerDashboard(ss);
    return { ok: true, message: 'All demo data cleared and system returned to LIVE mode.' };
  });
}

// ==================== MENU WRAPPERS ====================

function assertAdminMenuAuthorized_(actionName) {
  var ss = getSpreadsheet();
  var config = loadConfig(ss);
  assertManagerAuthorized_(ss, 'MENU:' + actionName, getCurrentActorEmail(), config);
}

function menuCheckMyAccess() {
  var ss = getSpreadsheet();
  var roleCtx = getUserRoleContext(getCurrentActorEmail(), ss);
  if (roleCtx.isAuthenticated) {
    rebuildAlloOpsMenu_(ss);
  }
  var msg = roleCtx.isAuthenticated
    ? ('Signed in as: ' + roleCtx.email + '\nRole: ' + roleCtx.role + '\nAlloOps menu has been refreshed for your role.')
    : 'User identity unavailable from Google Session. Sign in with an authorized Google account.';
  if (typeof SpreadsheetApp !== 'undefined' && SpreadsheetApp.getUi) {
    var ui = SpreadsheetApp.getUi();
    if (ui && ui.alert) {
      ui.alert(msg);
      return;
    }
  }
  toastSafe_(ss, msg, 'AlloOps Access');
}

function menuRefreshMyAccess() {
  return menuCheckMyAccess();
}

function menuRefreshEmployeeDashboard() {
  refreshEmployeeDashboard();
  toastSafe_(getSpreadsheet(), 'Employee task view refreshed.', 'AlloOps');
}

function menuSetupSystem() {
  assertAdminMenuAuthorized_('setupSystem');
  var res = setupSystem();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuMigrateConfig() {
  assertAdminMenuAuthorized_('migrateConfig');
  var res = migrateMissingConfig();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuRefreshDashboards() {
  assertAdminMenuAuthorized_('refreshDashboards');
  refreshEmployeeDashboard();
  refreshManagerDashboard();
  toastSafe_(getSpreadsheet(), 'Dashboards refreshed.', 'AlloOps');
}

function menuRunSLAMonitor() {
  assertAdminMenuAuthorized_('runSLAMonitor');
  var res = runSLAMonitor();
  SpreadsheetApp.getUi().alert(
    'SLA Monitor Complete:\n' +
    'Checked: ' + res.checked + '\n' +
    'Marked Overdue: ' + res.markedOverdue + '\n' +
    'Reminders: ' + res.remindersSent + '\n' +
    'Manager Alerts: ' + res.managerAlertsSent + '\n' +
    'Escalations: ' + res.escalationsSent
  );
}

function menuGenerateCycles() {
  assertAdminMenuAuthorized_('generateCycles');
  var res = generateCyclesForAllTasks();
  refreshEmployeeDashboard();
  refreshManagerDashboard();
  toastSafe_(getSpreadsheet(), 'Generated ' + res.createdCount + ' new cycle(s).', 'AlloOps');
}

function menuEnableDemoMode() {
  assertAdminMenuAuthorized_('enableDemoMode');
  enableDemoMode();
  SpreadsheetApp.getUi().alert('Demo Mode enabled (DRY_RUN_MODE=TRUE).');
}

function menuDisableDemoMode() {
  assertAdminMenuAuthorized_('disableDemoMode');
  disableDemoMode();
  SpreadsheetApp.getUi().alert('Returned to LIVE Mode.');
}

function menuSeedDemoScenario() {
  assertAdminMenuAuthorized_('seedDemoScenario');
  var res = seedDemoScenario();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuAdvanceDemoTime65Min() {
  assertAdminMenuAuthorized_('advanceDemoTime65Min');
  var ss = getSpreadsheet();
  var config = loadConfig(ss);
  var now = getNow(config);
  var next = new Date(now.getTime() + 65 * 60 * 1000);
  setConfigValue(ss, 'DEMO_MODE', 'TRUE');
  setConfigValue(ss, 'DEMO_SIMULATED_NOW', formatTimestampIST(next));
  var res = runSLAMonitor(ss);
  SpreadsheetApp.getUi().alert(
    'Simulated time advanced to ' + formatTimestampIST(next) + '\n' +
    'Manager Alerts: ' + res.managerAlertsSent + '\n' +
    'Leadership Escalations: ' + res.escalationsSent
  );
}

function menuResetDemoData() {
  assertAdminMenuAuthorized_('resetDemoData');
  var res = resetDemoData();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuInstallTriggers() {
  assertAdminMenuAuthorized_('installTriggers');
  var res = installTriggers();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuRemoveTriggers() {
  assertAdminMenuAuthorized_('removeTriggers');
  removeTriggers();
  SpreadsheetApp.getUi().alert('AlloOps triggers removed.');
}

function menuSyncEmployeeAssignments() {
  var res = syncEmployeeAssignments();
  SpreadsheetApp.getUi().alert(
    'Employee Assignment Sync Complete:\n' +
    'Updated Cycles: ' + res.syncedCount + '\n' +
    'Preserved/Skipped Cycles: ' + res.skippedCount
  );
}

function menuSyncProofTypeChanges() {
  assertAdminMenuAuthorized_('syncProofTypeChanges');
  var res = syncProofTypeChanges();
  SpreadsheetApp.getUi().alert(
    'Proof Type Sync Complete:\n' +
    'Updated Eligible PENDING Cycles: ' + res.syncedCount + '\n' +
    'Preserved/Skipped Cycles: ' + res.skippedCount
  );
}

function menuSyncRecurrenceChanges() {
  assertAdminMenuAuthorized_('syncRecurrenceChanges');
  var res = syncRecurrenceConfigChanges();
  SpreadsheetApp.getUi().alert(
    'Recurrence Config Sync Complete:\n' +
    'Reconciled Future PENDING Cycles: ' + res.reconciledCount + '\n' +
    'Preserved/Skipped Cycles: ' + res.skippedCount
  );
}

function menuInspectDeadlines() {
  var res = inspectAndRepairDeadlines(false);
  var lines = res.eligible.slice(0, 10).map(function (e) {
    return e.cycleId + ': ' + e.currentDueTimestamp + ' -> ' + e.expectedDueTimestamp;
  });
  SpreadsheetApp.getUi().alert(
    'Deadline Inspection (Dry-Run):\n' +
    'Total Mismatches: ' + res.totalMismatches + '\n' +
    'Eligible PENDING to Repair: ' + res.eligibleCount + '\n' +
    'Preserved/Skipped: ' + res.skippedCount + '\n\n' +
    (lines.length > 0 ? lines.join('\n') : 'All timestamps match configured deadlines.')
  );
}

function menuRepairDeadlines() {
  var ui = SpreadsheetApp.getUi();
  var preview = inspectAndRepairDeadlines(false);
  if (preview.eligibleCount === 0) {
    ui.alert('No eligible PENDING cycles need deadline repair (Skipped/Preserved: ' + preview.skippedCount + ').');
    return;
  }
  var resp = ui.alert(
    'Confirm Deadline Repair',
    'Repair ' + preview.eligibleCount + ' eligible PENDING cycle(s) to match Task_Master Deadline_Time?\n' +
    '(Completed, submitted-evidence, and already-alerted/escalated cycles will be preserved: ' + preview.skippedCount + ')',
    ui.ButtonSet.YES_NO
  );
  if (resp === ui.Button.YES) {
    var res = inspectAndRepairDeadlines(true);
    ui.alert('Repaired ' + res.repairedCount + ' PENDING cycle(s). All changes audited.');
  }
}

function menuSetDailySelfConfirm() {
  assertAdminMenuAuthorized_('setDailySelfConfirm');
  setDailyCompletionMethod(PROOF_TYPE.SELF_CONFIRMATION);
  SpreadsheetApp.getUi().alert('Daily task mode set to SELF_CONFIRMATION.');
}

function menuSetDailyEvidence() {
  assertAdminMenuAuthorized_('setDailyEvidence');
  setDailyCompletionMethod(PROOF_TYPE.EVIDENCE_REQUIRED);
  SpreadsheetApp.getUi().alert('Daily task mode set to EVIDENCE_REQUIRED.');
}

function menuRunLiveTests() {
  assertAdminMenuAuthorized_('runLiveTests');
  var report = runLiveIntegrationTests();
  SpreadsheetApp.getUi().alert(report.summaryText);
}

function menuRunLiveTestBatch1() { assertAdminMenuAuthorized_('runLiveTestBatch1'); showBatchResult_(runLiveTestBatch('BATCH_1')); }
function menuRunLiveTestBatch2() { assertAdminMenuAuthorized_('runLiveTestBatch2'); showBatchResult_(runLiveTestBatch('BATCH_2')); }
function menuRunLiveTestBatch3() { assertAdminMenuAuthorized_('runLiveTestBatch3'); showBatchResult_(runLiveTestBatch('BATCH_3')); }
function menuRunLiveTestBatch4() { assertAdminMenuAuthorized_('runLiveTestBatch4'); showBatchResult_(runLiveTestBatch('BATCH_4')); }

function showBatchResult_(r) {
  SpreadsheetApp.getUi().alert(
    '[' + r.status + '] ' + r.label + '\n' +
    'Duration: ' + r.durationMs + ' ms\n' +
    'Run ID: ' + r.runId + '\n' +
    (r.passed ? r.detail : ('Error: ' + r.error))
  );
}

function menuViewLiveTestReport() {
  assertAdminMenuAuthorized_('viewLiveTestReport');
  SpreadsheetApp.getUi().alert(getConsolidatedLiveTestReport().summaryText);
}

function menuClearLiveTestResults() {
  assertAdminMenuAuthorized_('clearLiveTestResults');
  var res = clearLiveTestResults();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuRecoverLiveTestState() {
  assertAdminMenuAuthorized_('recoverLiveTestState');
  var res = recoverInterruptedLiveTest_();
  SpreadsheetApp.getUi().alert(res.message);
}

/**
 * Backward-compatible entry point: delegates to the resumable batched runner.
 */
function runLiveIntegrationTests(ssOverride) {
  return runRemainingLiveTestBatches(ssOverride);
}

if (typeof module !== 'undefined') {
  module.exports = {
    onOpen: onOpen,
    onEdit: onEdit,
    buildRoleMenuDescriptor: buildRoleMenuDescriptor,
    showManagerSidebar: showManagerSidebar,
    handleSheetEdit: handleSheetEdit,
    scheduledRunSLAMonitor: scheduledRunSLAMonitor,
    scheduledGenerateCycles: scheduledGenerateCycles,
    installTriggers: installTriggers,
    removeTriggers: removeTriggers,
    setDailyCompletionMethod: setDailyCompletionMethod,
    enableDemoMode: enableDemoMode,
    disableDemoMode: disableDemoMode,
    seedDemoScenario: seedDemoScenario,
    resetDemoData: resetDemoData,
    runLiveIntegrationTests: runLiveIntegrationTests
  };
}
