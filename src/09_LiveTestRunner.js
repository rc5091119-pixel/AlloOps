/**
 * AlloOps — Batched, Resumable, Timeout-Safe Live Integration Test Runner
 *
 * Isolates all test records with unique runId prefixes (LTEST-<id>-...),
 * forces DRY_RUN_MODE=TRUE, snapshots/restores Configuration via PropertiesService
 * for timeout recovery, and persists per-batch results for resumability.
 */

var LIVE_TEST_BATCHES = {
  BATCH_1: {
    key: 'BATCH_1',
    label: 'Batch 1 (Tests 1-2: Recurrence & Single-Point Ticket)',
    scenarios: ['Test 1 — Recurring cycle', 'Test 2 — Single-point completion']
  },
  BATCH_2: {
    key: 'BATCH_2',
    label: 'Batch 2 (Test 3: Daily Task Modes)',
    scenarios: ['Test 3 — Daily task (SELF_CONFIRMATION & EVIDENCE_REQUIRED code)']
  },
  BATCH_3: {
    key: 'BATCH_3',
    label: 'Batch 3 (Tests 4-5: Same-Day Alert & Manager Ack)',
    scenarios: ['Test 4 — Same-day manager alert', 'Test 5 — Manager acknowledgement & completion']
  },
  BATCH_4: {
    key: 'BATCH_4',
    label: 'Batch 4 (Tests 6-8: Escalation, Timing & Dedupe)',
    scenarios: ['Test 6 — Leadership escalation', 'Test 7 — Escalation timing', 'Test 8 — Duplicate prevention']
  }
};

var LIVE_TEST_PROPS = {
  SNAPSHOT: 'ALLOOPS_LIVE_TEST_SNAPSHOT',
  RESULTS: 'ALLOOPS_LIVE_TEST_RESULTS'
};
var LIVE_TEST_VERSION = '2.0.0';

function generateLiveTestRunId_() {
  return 'LTEST-' + new Date().getTime().toString(36).toUpperCase() + '-' + Math.floor(Math.random() * 1000).toString(36).toUpperCase();
}

function loadLiveTestResults_() {
  var raw = getScriptProp_(LIVE_TEST_PROPS.RESULTS);
  if (!raw) return {};
  try {
    var parsed = JSON.parse(raw) || {};
    if (parsed.__version !== LIVE_TEST_VERSION) {
      return {};
    }
    return parsed;
  } catch (e) {
    return {};
  }
}

function saveLiveTestResults_(resultsObj) {
  var out = {};
  Object.keys(resultsObj || {}).forEach(function (k) { out[k] = resultsObj[k]; });
  out.__version = LIVE_TEST_VERSION;
  setScriptProp_(LIVE_TEST_PROPS.RESULTS, JSON.stringify(out));
}

function clearLiveTestResults(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  assertManagerAuthorized_(ss, 'CLEAR_LIVE_TEST_RESULTS', getCurrentActorEmail(), getTrustedAuthConfig_(ss));
  setScriptProp_(LIVE_TEST_PROPS.RESULTS, '{}');
  return { ok: true, message: 'Cleared saved live integration test batch results.' };
}

/**
 * Deletes only rows belonging to a specific test runId, preserving all live
 * records, audit/notification history, and manually created DEMO-* records.
 */
function cleanupLiveTestRun_(ss, runId) {
  if (!runId) return 0;
  var deleted = 0;
  var targets = [
    { sheetName: SHEETS.TASK_MASTER, colName: 'Task_ID' },
    { sheetName: SHEETS.TASK_CYCLES, colName: 'Cycle_ID' },
    { sheetName: SHEETS.NOTIFICATION_LOG, colName: 'Cycle_ID' },
    { sheetName: SHEETS.AUDIT_LOG, colName: 'Target_ID' }
  ];

  targets.forEach(function (t) {
    var sheet = ss.getSheetByName(t.sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return;
    var values = sheet.getDataRange().getValues();
    var headers = values[0];
    var colIdx = headers.indexOf(t.colName);
    var detailsIdx = headers.indexOf('Details');
    if (colIdx === -1) return;

    for (var r = values.length - 1; r >= 1; r--) {
      var cellVal = String(values[r][colIdx] || '');
      var detailsVal = detailsIdx !== -1 ? String(values[r][detailsIdx] || '') : '';
      if (cellVal.indexOf(runId) !== -1 || detailsVal.indexOf(runId) !== -1) {
        sheet.deleteRow(r + 1);
        deleted++;
      }
    }
  });

  return deleted;
}

function createIsolatedLiveTestTask_(ss, taskId, opts) {
  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var nowStr = formatTimestampIST(new Date());
  var rowObj = {
    Task_ID: taskId,
    Task_Name: opts.Task_Name || ('Isolated Live Test ' + taskId),
    Assigned_To: opts.Assigned_To || 'Employee B',
    Employee_Email: opts.Employee_Email || 'employee.b@example.com',
    Recurrence_Type: opts.Recurrence_Type || RECURRENCE_TYPE.INTERVAL_DAYS,
    Recurrence_Days: opts.Recurrence_Days !== undefined ? String(opts.Recurrence_Days) : '7',
    Recurrence_Mode: opts.Recurrence_Mode || RECURRENCE_MODE.FIXED_SCHEDULE,
    Proof_Type: opts.Proof_Type || PROOF_TYPE.TICKET_ID,
    Ticket_Regex: opts.Ticket_Regex || '^TKT-[0-9]+$|^LTEST-[A-Z0-9-]+$',
    Deadline_Time: opts.Deadline_Time || '17:00',
    Active: opts.Active !== undefined ? opts.Active : 'FALSE',
    Notes: 'Temporary isolated live test task (' + taskId + ')',
    Created_At: nowStr,
    Updated_At: nowStr,
    Initial_Due_Date: opts.Initial_Due_Date || '2026-12-01',
    Action_Window_Days: opts.Action_Window_Days !== undefined ? String(opts.Action_Window_Days) : '7'
  };
  appendSheetObject(tmSheet, HEADERS.TASK_MASTER, rowObj);
  return rowObj;
}

/**
 * Recovers from an interrupted/timed-out test run using the PropertiesService snapshot.
 */
function recoverInterruptedLiveTest_(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var rawSnap = getScriptProp_(LIVE_TEST_PROPS.SNAPSHOT);
  if (!rawSnap) {
    return { recovered: false, message: 'No interrupted live test snapshot found.' };
  }

  var snap;
  try {
    snap = JSON.parse(rawSnap);
  } catch (e) {
    setScriptProp_(LIVE_TEST_PROPS.SNAPSHOT, '');
    return { recovered: false, message: 'Corrupt snapshot cleared.' };
  }

  var deleted = 0;
  if (snap && snap.runId) {
    deleted = cleanupLiveTestRun_(ss, snap.runId);
  }
  if (snap) {
    if (snap.prevDemoMode !== undefined) setConfigValue(ss, 'DEMO_MODE', snap.prevDemoMode);
    if (snap.prevSimNow !== undefined) setConfigValue(ss, 'DEMO_SIMULATED_NOW', snap.prevSimNow);
    if (snap.prevDryRun !== undefined) setConfigValue(ss, 'DRY_RUN_MODE', snap.prevDryRun);
    if (snap.prevRequireEv !== undefined) setConfigValue(ss, 'REQUIRE_EVIDENCE_ON_OVERDUE', snap.prevRequireEv);
  }

  setScriptProp_(LIVE_TEST_PROPS.SNAPSHOT, '');
  return {
    recovered: true,
    runId: snap ? snap.runId : '',
    deletedRows: deleted,
    message: 'Recovered interrupted test run ' + (snap ? snap.runId : '') + ' (deleted ' + deleted + ' temp rows and restored Configuration).'
  };
}

function beginIsolatedLiveTest_(ss, simulatedNowIso) {
  // Auto-recover if a prior run timed out before cleanup
  recoverInterruptedLiveTest_(ss);

  var config = loadConfig(ss);
  var runId = generateLiveTestRunId_();
  var snapshot = {
    runId: runId,
    prevDemoMode: String(config.DEMO_MODE || 'FALSE'),
    prevSimNow: String(config.DEMO_SIMULATED_NOW || ''),
    prevDryRun: String(config.DRY_RUN_MODE || 'TRUE'),
    prevRequireEv: String(config.REQUIRE_EVIDENCE_ON_OVERDUE || 'TRUE'),
    startedAt: formatTimestampIST(new Date())
  };
  setScriptProp_(LIVE_TEST_PROPS.SNAPSHOT, JSON.stringify(snapshot));

  // Force isolated Demo + Dry-Run mode (never send real emails)
  setConfigValue(ss, 'DRY_RUN_MODE', 'TRUE');
  setConfigValue(ss, 'DEMO_MODE', 'TRUE');
  setConfigValue(ss, 'DEMO_SIMULATED_NOW', simulatedNowIso);

  return { runId: runId, config: loadConfig(ss) };
}

function finishIsolatedLiveTest_(ss, runId) {
  recoverInterruptedLiveTest_(ss);
  if (runId) {
    cleanupLiveTestRun_(ss, runId);
  }
}

/**
 * Executes a single live integration test batch safely under ScriptLock.
 */
function runLiveTestBatch(batchKey, ssOverride) {
  return withScriptLock(function () {
    var batchMeta = LIVE_TEST_BATCHES[batchKey];
    if (!batchMeta) {
      throw new Error('Unknown live test batch: ' + batchKey);
    }

    var ss = getSpreadsheet(ssOverride);
    assertManagerAuthorized_(ss, 'LIVE_TEST_BATCH:' + batchKey, getCurrentActorEmail(), getTrustedAuthConfig_(ss));
    var startMs = new Date().getTime();
    var simDate = '2026-12-01';
    var simIso = simDate + 'T10:00:00+05:30';
    if (batchKey === 'BATCH_3' || batchKey === 'BATCH_4') {
      simIso = simDate + 'T17:15:00+05:30';
    }

    var ctxInfo = beginIsolatedLiveTest_(ss, simIso);
    var runId = ctxInfo.runId;
    var passed = false;
    var detail = '';
    var errorMsg = '';

    try {
      var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
      var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
      var nlSheet = ss.getSheetByName(SHEETS.NOTIFICATION_LOG);
      if (!tmSheet || !tcSheet || !nlSheet) {
        throw new Error('Required sheets missing. Run setupSystem() first.');
      }
      var cfg = loadConfig(ss);

      if (batchKey === 'BATCH_1') {
        var isoTaskId1 = runId + '-T7';
        var taskB = createIsolatedLiveTestTask_(ss, isoTaskId1, {
          Assigned_To: 'Employee B',
          Employee_Email: 'employee.b@example.com',
          Recurrence_Type: RECURRENCE_TYPE.INTERVAL_DAYS,
          Recurrence_Days: '7',
          Recurrence_Mode: RECURRENCE_MODE.FIXED_SCHEDULE,
          Proof_Type: PROOF_TYPE.TICKET_ID,
          Active: 'TRUE',
          Initial_Due_Date: simDate,
          Action_Window_Days: '7'
        });

        generateCyclesForAllTasksInternal_(ss, { isDemo: true, taskIdFilter: isoTaskId1 });
        var c1Id = generateDeterministicCycleId(isoTaskId1, simDate, true);
        var nextDue = calculateNextDueDate(taskB, simDate, cfg);
        var expectedNextId = generateDeterministicCycleId(isoTaskId1, nextDue, true);

        var comp = submitTicketCompletionInternal_(c1Id, 'LTEST-101', taskB.Employee_Email, ss);
        var nextCycle = findCycleById_(tcSheet, expectedNextId);
        passed = (comp.status === CYCLE_STATUS.COMPLETED) && !!nextCycle && (nextCycle.Status === CYCLE_STATUS.PENDING);
        detail = 'Completed ' + c1Id + '; isolated next cycle ' + (nextCycle ? nextCycle.Cycle_ID : 'none') + ' verified.';
      } else if (batchKey === 'BATCH_2') {
        var isoTaskId2 = runId + '-T1';
        var taskA = createIsolatedLiveTestTask_(ss, isoTaskId2, {
          Assigned_To: 'Employee A',
          Employee_Email: 'employee.a@example.com',
          Recurrence_Type: RECURRENCE_TYPE.WORKING_DAILY,
          Recurrence_Days: '1',
          Recurrence_Mode: RECURRENCE_MODE.FIXED_SCHEDULE,
          Proof_Type: PROOF_TYPE.SELF_CONFIRMATION,
          Active: 'FALSE',
          Initial_Due_Date: simDate,
          Action_Window_Days: '1'
        });

        // 3A: Self-confirmation cycle
        var cSelf = buildCycleObject(taskA, simDate, cfg, true);
        cSelf.Cycle_ID = runId + '-T1-SELF';
        cSelf.Proof_Type = PROOF_TYPE.SELF_CONFIRMATION;
        appendSheetObject(tcSheet, HEADERS.TASK_CYCLES, cSelf);
        var selfRes = submitDailySelfConfirmationInternal_(cSelf.Cycle_ID, taskA.Employee_Email, ss);

        // 3B: Evidence-required cycle & deterministic verification code check
        var cEv = buildCycleObject(taskA, simDate, cfg, true);
        cEv.Cycle_ID = runId + '-T1-EV';
        cEv.Proof_Type = PROOF_TYPE.EVIDENCE_REQUIRED;
        cEv.Verification_Code = generateVerificationCode(cEv.Cycle_ID);
        appendSheetObject(tcSheet, HEADERS.TASK_CYCLES, cEv);

        passed = (selfRes.status === CYCLE_STATUS.COMPLETED) && /^AO-[A-Z0-9]{6}$/.test(cEv.Verification_Code);
        detail = 'Self-confirm=' + selfRes.status + '; Evidence code=' + cEv.Verification_Code;
      } else if (batchKey === 'BATCH_3') {
        var isoTaskId3 = runId + '-T7-SLA';
        var taskB3 = createIsolatedLiveTestTask_(ss, isoTaskId3, {
          Assigned_To: 'Employee B',
          Employee_Email: 'employee.b@example.com',
          Recurrence_Type: RECURRENCE_TYPE.INTERVAL_DAYS,
          Recurrence_Days: '7',
          Recurrence_Mode: RECURRENCE_MODE.FIXED_SCHEDULE,
          Proof_Type: PROOF_TYPE.TICKET_ID,
          Active: 'FALSE',
          Initial_Due_Date: simDate,
          Action_Window_Days: '7'
        });

        setConfigValue(ss, 'REQUIRE_EVIDENCE_ON_OVERDUE', 'FALSE');
        var c3 = buildCycleObject(taskB3, simDate, cfg, true);
        c3.Cycle_ID = runId + '-T7-SLA-CYC';
        appendSheetObject(tcSheet, HEADERS.TASK_CYCLES, c3);

        var sla1 = runSLAMonitorInternal_(ss, { taskIdFilter: isoTaskId3 });
        var afterOverdue = findCycleById_(tcSheet, c3.Cycle_ID);
        var ack = acknowledgeOverdueCycleInternal_(c3.Cycle_ID, runId + ' ack', 'Follow up', cfg.MANAGER_EMAIL, ss);
        var compAfterAck = submitTicketCompletionInternal_(c3.Cycle_ID, 'LTEST-ACK-1', taskB3.Employee_Email, ss);
        var c3Alerts = readSheetObjects(nlSheet).filter(function (l) {
          return String(l.Cycle_ID) === c3.Cycle_ID && String(l.Event_Type) === NOTIFICATION_EVENT.MANAGER_ALERT;
        });

        passed = (afterOverdue && afterOverdue.Status === CYCLE_STATUS.OVERDUE) &&
          (sla1.dryRun === true) &&
          (c3Alerts.length === 1) &&
          (ack.underlyingStatus === CYCLE_STATUS.OVERDUE) &&
          (compAfterAck.status === CYCLE_STATUS.COMPLETED);
        detail = 'Overdue detected, exact DRY_RUN alert logged, Ack preserved OVERDUE, then completed.';
      } else if (batchKey === 'BATCH_4') {
        var isoTaskId4 = runId + '-T15-ESC';
        var taskC = createIsolatedLiveTestTask_(ss, isoTaskId4, {
          Assigned_To: 'Employee C',
          Employee_Email: 'employee.c@example.com',
          Recurrence_Type: RECURRENCE_TYPE.INTERVAL_DAYS,
          Recurrence_Days: '15',
          Recurrence_Mode: RECURRENCE_MODE.FIXED_SCHEDULE,
          Proof_Type: PROOF_TYPE.TICKET_ID,
          Active: 'FALSE',
          Initial_Due_Date: simDate,
          Action_Window_Days: '15'
        });

        // Branch 1: Missing Manager Ack -> Leadership Escalation
        var cAckEsc = buildCycleObject(taskC, simDate, cfg, true);
        cAckEsc.Cycle_ID = runId + '-ESC-ACK';
        appendSheetObject(tcSheet, HEADERS.TASK_CYCLES, cAckEsc);

        // Branch 2: Manager Acknowledged, but Resolution SLA (11:00 AM next working day) exceeded -> Leadership Escalation
        var cResEsc = buildCycleObject(taskC, simDate, cfg, true);
        cResEsc.Cycle_ID = runId + '-ESC-RES';
        appendSheetObject(tcSheet, HEADERS.TASK_CYCLES, cResEsc);

        // 17:15 -> OVERDUE + DRY_RUN Manager Alerts for both
        var rAlert = runSLAMonitorInternal_(ss, { taskIdFilter: isoTaskId4 });
        acknowledgeOverdueCycleInternal_(cResEsc.Cycle_ID, runId + ' acked', 'Monitoring', cfg.MANAGER_EMAIL, ss);

        // Advance +65 min -> 18:20 -> Ack SLA Escalation for cAckEsc only
        setConfigValue(ss, 'DEMO_SIMULATED_NOW', simDate + 'T18:20:00+05:30');
        runSLAMonitorInternal_(ss, { taskIdFilter: isoTaskId4 });

        // Advance past 11:00 AM next working day (2026-12-02T11:05:00+05:30) -> Resolution SLA Escalation for cResEsc
        setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-02T11:05:00+05:30');
        runSLAMonitorInternal_(ss, { taskIdFilter: isoTaskId4 });

        // Repeat run -> 0 duplicate notification rows for either test cycle
        runSLAMonitorInternal_(ss, { taskIdFilter: isoTaskId4 });

        var logs = readSheetObjects(nlSheet);
        var ackEscLogs = logs.filter(function (l) {
          return String(l.Cycle_ID) === cAckEsc.Cycle_ID && String(l.Event_Type) === NOTIFICATION_EVENT.LEADERSHIP_ESCALATION;
        });
        var resEscLogs = logs.filter(function (l) {
          return String(l.Cycle_ID) === cResEsc.Cycle_ID && String(l.Event_Type) === NOTIFICATION_EVENT.LEADERSHIP_ESCALATION;
        });

        passed = (rAlert.dryRun === true) && (ackEscLogs.length === 1) && (resEscLogs.length === 1);
        detail = 'Both escalation branches verified (AckSLA=' + ackEscLogs.length + ', ResSLA=' + resEscLogs.length + ') with 0 duplicates.';
      }
    } catch (err) {
      passed = false;
      errorMsg = err && err.message ? err.message : String(err);
    } finally {
      finishIsolatedLiveTest_(ss, runId);
    }

    var durationMs = new Date().getTime() - startMs;
    var allResults = loadLiveTestResults_();
    allResults[batchKey] = {
      batchKey: batchKey,
      label: batchMeta.label,
      scenarios: batchMeta.scenarios,
      status: passed ? 'PASSED' : 'FAILED',
      passed: passed,
      durationMs: durationMs,
      detail: detail,
      error: errorMsg,
      runId: runId,
      environment: 'LIVE_SHEET_DEMO_DRY_RUN',
      executedAt: formatTimestampIST(new Date())
    };
    saveLiveTestResults_(allResults);

    return allResults[batchKey];
  });
}

/**
 * Resumable runner: executes only batches not yet marked PASSED.
 */
function runRemainingLiveTestBatches(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  assertManagerAuthorized_(ss, 'RUN_REMAINING_LIVE_TESTS', getCurrentActorEmail(), getTrustedAuthConfig_(ss));
  var keys = ['BATCH_1', 'BATCH_2', 'BATCH_3', 'BATCH_4'];
  var results = loadLiveTestResults_();
  var executed = [];

  for (var i = 0; i < keys.length; i++) {
    var k = keys[i];
    if (results[k] && results[k].passed) {
      continue;
    }
    var res = runLiveTestBatch(k, ss);
    executed.push(res);
  }

  var report = getConsolidatedLiveTestReport();
  report.executedThisRun = executed.length;
  return report;
}

/**
 * Returns consolidated status across all 4 batches / 8 mandatory scenarios.
 */
function getConsolidatedLiveTestReport() {
  var saved = loadLiveTestResults_();
  var keys = ['BATCH_1', 'BATCH_2', 'BATCH_3', 'BATCH_4'];
  var lines = [];
  var passedBatches = 0;

  keys.forEach(function (k) {
    var meta = LIVE_TEST_BATCHES[k];
    var r = saved[k];
    if (r) {
      if (r.passed) passedBatches++;
      lines.push(
        '[' + r.status + '] ' + meta.label + ' (' + r.durationMs + ' ms, ' + r.environment + ')\n' +
        '  Scenarios: ' + meta.scenarios.join(', ') + '\n' +
        '  ' + (r.passed ? r.detail : ('Error: ' + r.error))
      );
    } else {
      lines.push('[NOT_RUN] ' + meta.label + '\n  Scenarios: ' + meta.scenarios.join(', '));
    }
  });

  var summaryText =
    'AlloOps Live Integration Test Report (' + passedBatches + '/4 batches passed)\n' +
    'Note: Live sheet batches run in isolated DRY_RUN_MODE=TRUE (no real emails sent).\n\n' +
    lines.join('\n\n');

  return {
    passedBatches: passedBatches,
    totalBatches: keys.length,
    batches: saved,
    summaryText: summaryText
  };
}

if (typeof module !== 'undefined') {
  module.exports = {
    LIVE_TEST_BATCHES: LIVE_TEST_BATCHES,
    runLiveTestBatch: runLiveTestBatch,
    runRemainingLiveTestBatches: runRemainingLiveTestBatches,
    getConsolidatedLiveTestReport: getConsolidatedLiveTestReport,
    clearLiveTestResults: clearLiveTestResults,
    recoverInterruptedLiveTest_: recoverInterruptedLiveTest_,
    cleanupLiveTestRun_: cleanupLiveTestRun_
  };
}
