/**
 * AlloOps — Custom Menu, Inline Edit Handler, Time-Driven Triggers, & Demonstration Mode
 */

function onOpen() {
  if (typeof SpreadsheetApp === 'undefined' || !SpreadsheetApp.getUi) return;
  var ui = SpreadsheetApp.getUi();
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
    .addItem('Install Time-Driven Triggers', 'menuInstallTriggers')
    .addItem('Remove AlloOps Triggers', 'menuRemoveTriggers')
    .addItem('Sync Employee Assignments', 'menuSyncEmployeeAssignments')
    .addItem('Sync Proof Type Changes', 'menuSyncProofTypeChanges')
    .addItem('Inspect Deadlines (Dry-Run)', 'menuInspectDeadlines')
    .addItem('Repair Eligible Pending Deadlines', 'menuRepairDeadlines')
    .addSeparator()
    .addItem('Set Daily Mode: SELF_CONFIRMATION', 'menuSetDailySelfConfirm')
    .addItem('Set Daily Mode: EVIDENCE_REQUIRED', 'menuSetDailyEvidence');

  ui.createMenu('AlloOps')
    .addItem('Open Employee Action Sidebar', 'showEmployeeSidebar')
    .addItem('Open Manager Review Sidebar', 'showManagerSidebar')
    .addSeparator()
    .addItem('Refresh Dashboards', 'menuRefreshDashboards')
    .addItem('Run SLA Monitor Now', 'menuRunSLAMonitor')
    .addItem('Generate Recurring Cycles', 'menuGenerateCycles')
    .addSeparator()
    .addSubMenu(demoMenu)
    .addSubMenu(adminMenu)
    .addToUi();
}

function showEmployeeSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('EmployeeSidebar')
    .setTitle('AlloOps — Employee Action')
    .setWidth(360);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showManagerSidebar() {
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
    if (row >= 2) {
      var cfgKey = String(sheet.getRange(row, 1).getValue() || '').trim();
      var cfgSnapshot = loadConfig(ss);
      try {
        assertManagerAuthorized_(ss, 'CONFIGURATION:' + cfgKey, getCurrentActorEmail(), cfgSnapshot);
        if (cfgKey === 'REQUIRE_EVIDENCE_ON_OVERDUE' && col === 2) {
          var rawPolicy = String(e.range.getValue() || '').trim().toUpperCase();
          if (rawPolicy !== 'TRUE' && rawPolicy !== 'FALSE') {
            throw new Error('REQUIRE_EVIDENCE_ON_OVERDUE must be TRUE or FALSE.');
          }
          e.range.setValue(rawPolicy);
          appendAuditLog(
            ss,
            getCurrentActorEmail(),
            'CONFIG_POLICY_CHANGED',
            'CONFIGURATION',
            cfgKey,
            { oldValue: e.oldValue !== undefined ? String(e.oldValue) : '', newValue: rawPolicy },
            String(cfgSnapshot.DEMO_MODE).toUpperCase() === 'TRUE',
            cfgSnapshot
          );
          refreshEmployeeDashboard(ss);
          refreshManagerDashboard(ss);
        }
      } catch (cfgErr) {
        if (e.oldValue !== undefined) {
          e.range.setValue(e.oldValue);
        } else {
          e.range.setValue('');
        }
        toastSafe_(ss, cfgErr.message || String(cfgErr), 'AlloOps Configuration Reverted');
      }
    }
    return;
  }

  // Task_Master sync: Assigned_To (col 3), Employee_Email (col 4), Proof_Type (col 8)
  if (sheet.getName() === SHEETS.TASK_MASTER) {
    if (row >= 2 && (col === 3 || col === 4 || col === 8)) {
      var taskId = String(sheet.getRange(row, 1).getValue() || '').trim();
      if (!taskId) return;
      try {
        if (col === 8) {
          var proofSync = withScriptLock(function () {
            return syncProofTypeChangesInternal_(getCurrentActorEmail(), ss, taskId);
          });
          toastSafe_(ss, 'Synced Proof_Type on ' + proofSync.syncedCount + ' pending cycle(s) for ' + taskId + '.', 'AlloOps Proof Type Sync');
        } else {
          var syncRes = withScriptLock(function () {
            return syncEmployeeAssignmentsInternal_(getCurrentActorEmail(), ss, taskId);
          });
          toastSafe_(ss, 'Synced ' + syncRes.syncedCount + ' cycle(s) for ' + taskId + '.', 'AlloOps Assignment Sync');
        }
      } catch (syncErr) {
        // Revert unauthorized or failed edit
        if (e.oldValue !== undefined) {
          e.range.setValue(e.oldValue);
        } else {
          e.range.setValue('');
        }
        toastSafe_(ss, syncErr.message || String(syncErr), 'AlloOps Sync Reverted');
      }
    }
    return;
  }

  if (sheet.getName() !== SHEETS.EMPLOYEE_DASHBOARD) return;

  // Filter dropdown changed
  if (row === 2 && col === 2) {
    refreshEmployeeDashboard(ss);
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
    var clean = String(method || '').trim().toUpperCase();
    if (clean !== PROOF_TYPE.SELF_CONFIRMATION && clean !== PROOF_TYPE.EVIDENCE_REQUIRED) {
      throw new Error('Invalid daily completion method: ' + clean);
    }
    var ss = getSpreadsheet(ssOverride);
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

function menuSetupSystem() {
  var res = setupSystem();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuRefreshDashboards() {
  refreshEmployeeDashboard();
  refreshManagerDashboard();
  toastSafe_(getSpreadsheet(), 'Dashboards refreshed.', 'AlloOps');
}

function menuRunSLAMonitor() {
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
  var res = generateCyclesForAllTasks();
  refreshEmployeeDashboard();
  refreshManagerDashboard();
  toastSafe_(getSpreadsheet(), 'Generated ' + res.createdCount + ' new cycle(s).', 'AlloOps');
}

function menuEnableDemoMode() {
  enableDemoMode();
  SpreadsheetApp.getUi().alert('Demo Mode enabled (DRY_RUN_MODE=TRUE).');
}

function menuDisableDemoMode() {
  disableDemoMode();
  SpreadsheetApp.getUi().alert('Returned to LIVE Mode.');
}

function menuSeedDemoScenario() {
  var res = seedDemoScenario();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuAdvanceDemoTime65Min() {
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
  var res = resetDemoData();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuInstallTriggers() {
  var res = installTriggers();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuRemoveTriggers() {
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
  var res = syncProofTypeChanges();
  SpreadsheetApp.getUi().alert(
    'Proof Type Sync Complete:\n' +
    'Updated Eligible PENDING Cycles: ' + res.syncedCount + '\n' +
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
  setDailyCompletionMethod(PROOF_TYPE.SELF_CONFIRMATION);
  SpreadsheetApp.getUi().alert('Daily task mode set to SELF_CONFIRMATION.');
}

function menuSetDailyEvidence() {
  setDailyCompletionMethod(PROOF_TYPE.EVIDENCE_REQUIRED);
  SpreadsheetApp.getUi().alert('Daily task mode set to EVIDENCE_REQUIRED.');
}

function menuRunLiveTests() {
  var report = runLiveIntegrationTests();
  SpreadsheetApp.getUi().alert(report.summaryText);
}

function menuRunLiveTestBatch1() { showBatchResult_(runLiveTestBatch('BATCH_1')); }
function menuRunLiveTestBatch2() { showBatchResult_(runLiveTestBatch('BATCH_2')); }
function menuRunLiveTestBatch3() { showBatchResult_(runLiveTestBatch('BATCH_3')); }
function menuRunLiveTestBatch4() { showBatchResult_(runLiveTestBatch('BATCH_4')); }

function showBatchResult_(r) {
  SpreadsheetApp.getUi().alert(
    '[' + r.status + '] ' + r.label + '\n' +
    'Duration: ' + r.durationMs + ' ms\n' +
    'Run ID: ' + r.runId + '\n' +
    (r.passed ? r.detail : ('Error: ' + r.error))
  );
}

function menuViewLiveTestReport() {
  SpreadsheetApp.getUi().alert(getConsolidatedLiveTestReport().summaryText);
}

function menuClearLiveTestResults() {
  var res = clearLiveTestResults();
  SpreadsheetApp.getUi().alert(res.message);
}

function menuRecoverLiveTestState() {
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
