const test = require('node:test');
const assert = require('node:assert/strict');
const { createGasContext } = require('./gasMock');

function setupLiveWithTime(isoTime, activeUser = 'manager@allo.test') {
  const env = createGasContext({ activeUserEmail: activeUser });
  const { ctx, ss } = env;
  ctx.setupSystem(ss);
  ctx.setConfigValue(ss, 'MANAGER_EMAIL', 'manager@allo.test');
  ctx.setConfigValue(ss, 'LEADERSHIP_EMAILS', 'ceo@allo.test,ops@allo.test');
  ctx.setConfigValue(ss, 'DRY_RUN_MODE', 'FALSE');
  ctx.setConfigValue(ss, 'DEMO_MODE', 'TRUE'); // Allows DEMO_SIMULATED_NOW without changing live logic
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', isoTime);
  ctx.setConfigValue(ss, 'DEMO_ACCEL_ACK_MINUTES', '60');
  return env;
}

test('Setup is idempotent and creates all 7 sheets + 4 mandatory tasks', () => {
  const { ctx, ss, lockState } = createGasContext();
  const r1 = ctx.setupSystem(ss);
  assert.equal(r1.ok, true);
  assert.equal(r1.createdSheets.length, 7);
  assert.equal(lockState.nestedViolation, false);
  assert.equal(lockState.acquireCount, lockState.releaseCount);

  const tm1 = ctx.readSheetObjects(ss.getSheetByName('Task_Master'));
  assert.equal(tm1.length, 4);

  // Modify a config value and run setupSystem() again
  ctx.setConfigValue(ss, 'MANAGER_EMAIL', 'custom.mgr@allo.test');
  const r2 = ctx.setupSystem(ss);
  assert.equal(r2.createdSheets.length, 0);

  const cfg = ctx.loadConfig(ss);
  assert.equal(cfg.MANAGER_EMAIL, 'custom.mgr@allo.test');
  assert.equal(cfg.ALLOW_UNAUTHENTICATED_EDIT_FALLBACK, 'FALSE');
  const tm2 = ctx.readSheetObjects(ss.getSheetByName('Task_Master'));
  assert.equal(tm2.length, 4);
});

test('Test 1 — Recurring cycle: completing 7-day task closes cycle and prepares next cycle', () => {
  const { ctx, ss, lockState } = setupLiveWithTime('2026-12-01T10:00:00+05:30');
  ctx.resetDemoData(ss);
  ctx.setConfigValue(ss, 'DEMO_MODE', 'TRUE');
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-01T10:00:00+05:30');
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const initialCycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  assert.equal(initialCycles.length, 1);
  assert.equal(initialCycles[0].Due_Date, '2026-12-01');

  const res = ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(initialCycles[0].Cycle_ID, 'TKT-7001', 'employee.b@example.com', ss));
  assert.equal(res.status, 'COMPLETED');
  assert.equal(lockState.nestedViolation, false);

  const afterCycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  assert.equal(afterCycles.length, 2);
  assert.equal(afterCycles[0].Status, 'COMPLETED');
  assert.equal(afterCycles[1].Status, 'PENDING');
  assert.equal(afterCycles[1].Due_Date, '2026-12-08');
});

test('Test 2 — Single-point completion via Employee_Dashboard inline edit updates all records', () => {
  const { ctx, ss, setActiveUser } = setupLiveWithTime('2026-12-01T11:00:00+05:30');
  ctx.generateCyclesForAllTasks();
  ctx.refreshEmployeeDashboard(ss);

  const empSheet = ss.getSheetByName('Employee_Dashboard');
  let targetRow = -1;
  for (let r = 6; r <= empSheet.getLastRow(); r++) {
    const cid = String(empSheet.getRange(r, 1).getValue());
    if (cid.includes('TASK-002')) {
      targetRow = r;
      break;
    }
  }
  assert.ok(targetRow >= 6);

  setActiveUser('employee.b@example.com');
  const range = empSheet.getRange(targetRow, 8); // Col H: Enter_Ticket_ID
  range.setValue('TKT-SINGLE-99');
  ctx.handleSheetEdit({ range }, ss);

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const updated = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID.includes('TASK-002') && c.Status === 'COMPLETED');
  assert.ok(updated);
  assert.equal(updated.Ticket_ID, 'TKT-SINGLE-99');

  const auditLogs = ctx.readSheetObjects(ss.getSheetByName('Audit_Log'));
  assert.ok(auditLogs.some((a) => a.Action === 'TASK_COMPLETED_TICKET' && a.Target_ID === updated.Cycle_ID));
});

test('Test 3 — Daily task supports SELF_CONFIRMATION and EVIDENCE_REQUIRED (with approve & reject)', () => {
  const { ctx, ss, driveFiles } = setupLiveWithTime('2026-12-01T12:00:00+05:30');
  ctx.generateCyclesForAllTasks();

  // 3A: Self confirmation
  const tcSheet = ss.getSheetByName('Task_Cycles');
  let dailyCycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Status === 'PENDING');
  const selfRes = ctx.withScriptLock(() => ctx.submitDailySelfConfirmationInternal_(dailyCycle.Cycle_ID, 'employee.a@example.com', ss));
  assert.equal(selfRes.status, 'COMPLETED');

  // 3B: Switch to EVIDENCE_REQUIRED for next cycle
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-02T12:00:00+05:30');
  ctx.generateCyclesForAllTasks();

  dailyCycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Due_Date === '2026-12-02');
  assert.equal(dailyCycle.Proof_Type, 'EVIDENCE_REQUIRED');
  assert.match(dailyCycle.Verification_Code, /^AO-[A-Z0-9]{6}$/);

  const evRes = ctx.withScriptLock(() => ctx.submitEvidenceCompletionInternal_({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'whatsapp_update.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('fake-png-data').toString('base64')
  }, 'employee.a@example.com', ss));
  assert.equal(evRes.status, 'EVIDENCE_SUBMITTED');
  assert.ok(driveFiles[evRes.evidenceFileId]);
  assert.equal(driveFiles[evRes.evidenceFileId].access, 'PRIVATE');

  // Manager rejects first without notes -> throws
  assert.throws(() => ctx.withScriptLock(() => ctx.reviewEvidenceInternal_(dailyCycle.Cycle_ID, 'REJECT', '', 'manager@allo.test', ss)));

  // Manager rejects with notes -> status becomes EVIDENCE_REJECTED
  const rejRes = ctx.withScriptLock(() => ctx.reviewEvidenceInternal_(dailyCycle.Cycle_ID, 'REJECT', 'Verification code not visible', 'manager@allo.test', ss));
  assert.equal(rejRes.status, 'EVIDENCE_REJECTED');

  // Employee re-submits -> EVIDENCE_SUBMITTED -> Manager approves -> EVIDENCE_VERIFIED
  ctx.withScriptLock(() => ctx.submitEvidenceCompletionInternal_({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'whatsapp_update_v2.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('fake-png-v2').toString('base64')
  }, 'employee.a@example.com', ss));
  const appRes = ctx.withScriptLock(() => ctx.reviewEvidenceInternal_(dailyCycle.Cycle_ID, 'APPROVE', 'Verified', 'manager@allo.test', ss));
  assert.equal(appRes.status, 'EVIDENCE_VERIFIED');
});

test('Test 4 & Test 5 — Same-day manager alert, manager acknowledgement (does not complete), then employee completion', () => {
  const env = setupLiveWithTime('2026-12-01T16:15:00+05:30');
  const { ctx, ss, sentEmails } = env;
  ctx.generateCyclesForAllTasks();

  // 4:15 PM -> sends employee reminders (4 tasks), no manager alerts yet
  const remRun = ctx.runSLAMonitor(ss);
  assert.equal(remRun.remindersSent, 4);
  assert.equal(remRun.managerAlertsSent, 0);

  // Advance to 5:15 PM same day -> missed 5:00 PM deadline -> Manager alerts sent
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-01T17:15:00+05:30');
  const alertRun = ctx.runSLAMonitor(ss);
  assert.equal(alertRun.markedOverdue, 4);
  assert.equal(alertRun.managerAlertsSent, 4);
  const mgrEmails = sentEmails.filter((e) => e.to === 'manager@allo.test');
  assert.equal(mgrEmails.length, 4);
  assert.match(mgrEmails[0].body, /Cycle ID:/);
  assert.match(mgrEmails[0].body, /Dashboard Link:/);

  // Test 5: Manager acknowledges TASK-002 -> remains OVERDUE until employee completes it
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const cycleB = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  const ack = ctx.withScriptLock(() => ctx.acknowledgeOverdueCycleInternal_(cycleB.Cycle_ID, 'Spoke with Employee B', 'Will finish by 6 PM', 'manager@allo.test', ss));
  assert.equal(ack.ackStatus, 'ACKNOWLEDGED');
  assert.equal(ack.underlyingStatus, 'OVERDUE');

  // Employee B subsequently completes the task -> closes cycle and prevents resolution escalation
  const comp = ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, 'TKT-LATE-200', 'employee.b@example.com', ss));
  assert.equal(comp.status, 'COMPLETED');
});

test('Test 6 & Test 7 — Leadership escalation on missing manager ack (60m) and resolution SLA (11:00 AM next working day)', () => {
  const env = setupLiveWithTime('2026-12-01T17:15:00+05:30');
  const { ctx, ss, sentEmails } = env;
  ctx.generateCyclesForAllTasks();
  ctx.runSLAMonitor(ss);

  // Manager acknowledges ONLY TASK-002, leaves TASK-001/003/004 unacknowledged
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const cycleB = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  ctx.withScriptLock(() => ctx.acknowledgeOverdueCycleInternal_(cycleB.Cycle_ID, 'Acknowledged', 'Monitoring', 'manager@allo.test', ss));

  // Advance +65 minutes (18:20 IST) -> TASK-001/003/004 escalate for missing manager ack; TASK-002 does NOT escalate yet
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-01T18:20:00+05:30');
  const esc1 = ctx.runSLAMonitor(ss);
  assert.equal(esc1.escalationsSent, 3);

  const cycleBAfter = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === cycleB.Cycle_ID);
  assert.equal(cycleBAfter.Leadership_Escalated, 'FALSE');

  // Advance to next working day 11:05 AM (2026-12-02T11:05:00+05:30) -> TASK-002 still unresolved -> escalates for RESOLUTION_SLA_EXCEEDED
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-02T11:05:00+05:30');
  const esc2 = ctx.runSLAMonitor(ss);
  assert.ok(esc2.escalationsSent >= 1);

  const cycleBFinal = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === cycleB.Cycle_ID);
  assert.equal(cycleBFinal.Leadership_Escalated, 'TRUE');
  assert.match(cycleBFinal.Escalation_Reason, /RESOLUTION_SLA_EXCEEDED/);
  assert.ok(sentEmails.some((e) => e.to.includes('ceo@allo.test') && e.subject.includes('ESCALATION')));
});

test('Test 8 — Duplicate prevention: repeated runs create zero duplicate cycles, completions, or emails', () => {
  const env = setupLiveWithTime('2026-12-01T19:00:00+05:30');
  const { ctx, ss, sentEmails } = env;
  ctx.generateCyclesForAllTasks();
  ctx.runSLAMonitor(ss);

  const emailCountAfterFirst = sentEmails.length;
  const cycleCountAfterFirst = ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).length;

  // Run 3 more times
  ctx.generateCyclesForAllTasks();
  ctx.runSLAMonitor(ss);
  ctx.runSLAMonitor(ss);

  assert.equal(sentEmails.length, emailCountAfterFirst);
  assert.equal(ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).length, cycleCountAfterFirst);

  // Duplicate completion attempt is blocked
  const cycleB = ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).find((c) => c.Task_ID === 'TASK-002');
  ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, 'TKT-ONCE-1', 'employee.b@example.com', ss));
  assert.throws(() => ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, 'TKT-TWICE-2', 'employee.b@example.com', ss)));
});

test('Edge cases: Invalid Ticket ID, Unauthorized actions, MailApp retry, Lock contention, and Demo reset', () => {
  const env = setupLiveWithTime('2026-12-01T17:15:00+05:30');
  const { ctx, ss, sentEmails, setMailFailCount, setLockShouldFail } = env;
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const cycleB = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002');

  // Invalid Ticket ID
  assert.throws(() => ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, 'ab', 'employee.b@example.com', ss)), /Invalid Ticket ID/);
  assert.throws(() => ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, '', 'employee.b@example.com', ss)), /Invalid Ticket ID/);

  // Unauthorized employee completion
  assert.throws(() => ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, 'TKT-1234', 'employee.c@example.com', ss)), /Unauthorized/);

  // Unauthorized manager acknowledgement
  assert.throws(() => ctx.withScriptLock(() => ctx.acknowledgeOverdueCycleInternal_(cycleB.Cycle_ID, 'self ack', 'none', 'employee.b@example.com', ss)), /Unauthorized/);

  // MailApp transient failures (fails twice, succeeds on 3rd attempt)
  setMailFailCount(2);
  const slaRes = ctx.runSLAMonitor(ss);
  assert.equal(slaRes.managerAlertsSent, 4);
  assert.ok(sentEmails.length >= 4);

  // Lock contention
  setLockShouldFail(true);
  assert.throws(() => ctx.runSLAMonitor(ss), /System is busy/);
  setLockShouldFail(false);

  // Demo reset removes only Is_Demo=TRUE rows
  ctx.resetDemoData(ss);
  const remainingDemo = ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).filter((c) => c.Is_Demo === 'TRUE');
  assert.equal(remainingDemo.length, 0);
});

test('Regression: Employee assignment sync updates eligible cycles, preserves completed/submitted/escalated, and reverts unauthorized Task_Master edits', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30');
  const { ctx, ss, setActiveUser } = env;
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const tmSheet = ss.getSheetByName('Task_Master');

  // Complete cycle 1 of TASK-002 under original employee.b@example.com
  const c1 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002');
  ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(c1.Cycle_ID, 'TKT-ORIG-1', 'employee.b@example.com', ss));

  const task3 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-003');
  const c3Overdue = ctx.buildCycleObject(task3, '2026-11-28', ctx.loadConfig(ss), true);
  c3Overdue.Cycle_ID = 'DEMO-TASK-003-2026-11-28';
  c3Overdue.Status = 'OVERDUE';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, c3Overdue);

  const c3Escalated = ctx.buildCycleObject(task3, '2026-11-20', ctx.loadConfig(ss), true);
  c3Escalated.Cycle_ID = 'DEMO-TASK-003-2026-11-20';
  c3Escalated.Status = 'OVERDUE';
  c3Escalated.Leadership_Escalated = 'TRUE';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, c3Escalated);

  const task1 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-001');
  const c1Ev = ctx.buildCycleObject(task1, '2026-11-29', ctx.loadConfig(ss), true);
  c1Ev.Cycle_ID = 'DEMO-TASK-001-2026-11-29';
  c1Ev.Status = 'EVIDENCE_SUBMITTED';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, c1Ev);

  // Unauthorized employee inline edit on Task_Master reverts oldValue
  setActiveUser('employee.b@example.com');
  const tmEmailCell = tmSheet.getRange(2, 4); // TASK-001 Employee_Email
  const origEmail = tmEmailCell.getValue();
  tmEmailCell.setValue('hijack@example.com');
  ctx.handleSheetEdit({ range: tmEmailCell, oldValue: origEmail }, ss);
  assert.equal(tmEmailCell.getValue(), origEmail);

  // Update Task_Master emails as authorized manager
  setActiveUser('manager@allo.test');
  const tasks = ctx.readSheetObjects(tmSheet);
  tasks.forEach((t) => {
    if (t.Task_ID === 'TASK-002') {
      t.Assigned_To = 'Employee B2';
      t.Employee_Email = 'employee.b2@example.com';
      ctx.writeSheetRowByIndex(tmSheet, ctx.HEADERS.TASK_MASTER, t._rowIndex, t);
    } else if (t.Task_ID === 'TASK-003') {
      t.Employee_Email = 'employee.c2@example.com';
      ctx.writeSheetRowByIndex(tmSheet, ctx.HEADERS.TASK_MASTER, t._rowIndex, t);
    } else if (t.Task_ID === 'TASK-001') {
      t.Employee_Email = 'employee.a2@example.com';
      ctx.writeSheetRowByIndex(tmSheet, ctx.HEADERS.TASK_MASTER, t._rowIndex, t);
    }
  });

  // Unauthorized employee cannot trigger reassignment
  assert.throws(
    () => ctx.withScriptLock(() => ctx.syncEmployeeAssignmentsInternal_('employee.b@example.com', ss)),
    /Unauthorized/
  );

  // Authorized manager runs sync
  const countBefore = ctx.readSheetObjects(tcSheet).length;
  const syncRes = ctx.syncEmployeeAssignments();
  assert.equal(syncRes.ok, true);
  assert.equal(ctx.readSheetObjects(tcSheet).length, countBefore);

  const allAfter = ctx.readSheetObjects(tcSheet);
  assert.equal(allAfter.find((c) => c.Cycle_ID === c1.Cycle_ID).Employee_Email, 'employee.b@example.com');
  assert.equal(allAfter.find((c) => c.Task_ID === 'TASK-002' && c.Status === 'PENDING').Employee_Email, 'employee.b2@example.com');
  assert.equal(allAfter.find((c) => c.Cycle_ID === 'DEMO-TASK-003-2026-11-28').Employee_Email, 'employee.c2@example.com');
  assert.equal(allAfter.find((c) => c.Cycle_ID === 'DEMO-TASK-003-2026-11-20').Employee_Email, 'employee.c@example.com');
  assert.equal(allAfter.find((c) => c.Cycle_ID === 'DEMO-TASK-001-2026-11-29').Employee_Email, 'employee.a@example.com');
});

test('Regression: Deadline inspection dry-run and repair fixes eligible PENDING 2026-11-30 17:00 IST while preserving completed/alerted cycles', () => {
  const { ctx, ss } = setupLiveWithTime('2026-11-30T10:00:00+05:30');
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const task4 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-004');
  // Simulate Google Sheets returning 17:00 as a Date object
  task4.Deadline_Time = new Date(Date.UTC(1899, 11, 30, 11, 30, 0));
  ctx.writeSheetRowByIndex(tmSheet, ctx.HEADERS.TASK_MASTER, task4._rowIndex, task4);

  ctx.generateCyclesForAllTasks();
  const c4 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-004' && c.Is_Demo === 'TRUE');
  assert.equal(c4.Due_Timestamp, '2026-11-30T17:00:00+05:30');

  // Inject an old broken midnight PENDING cycle and a broken midnight COMPLETED cycle
  const brokenPending = ctx.buildCycleObject(task4, '2026-11-30', ctx.loadConfig(ss), false);
  brokenPending.Cycle_ID = 'BROKEN-PENDING-1';
  brokenPending.Due_Timestamp = '2026-11-30T00:00:00+05:30';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, brokenPending);

  const brokenCompleted = ctx.buildCycleObject(task4, '2026-11-29', ctx.loadConfig(ss), false);
  brokenCompleted.Cycle_ID = 'BROKEN-COMPLETED-1';
  brokenCompleted.Status = 'COMPLETED';
  brokenCompleted.Due_Timestamp = '2026-11-29T00:00:00+05:30';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, brokenCompleted);

  // Dry-run report
  const preview = ctx.inspectAndRepairDeadlines(false);
  assert.equal(preview.dryRun, true);
  assert.equal(preview.eligibleCount, 1);
  assert.equal(preview.skippedCount, 1);
  assert.equal(preview.repairedCount, 0);

  // Explicit repair
  const repaired = ctx.inspectAndRepairDeadlines(true);
  assert.equal(repaired.repairedCount, 1);
  const afterCycles = ctx.readSheetObjects(tcSheet);
  assert.equal(afterCycles.find((c) => c.Cycle_ID === 'BROKEN-PENDING-1').Due_Timestamp, '2026-11-30T17:00:00+05:30');
  assert.equal(afterCycles.find((c) => c.Cycle_ID === 'BROKEN-COMPLETED-1').Due_Timestamp, '2026-11-29T00:00:00+05:30');
});

test('Regression: Scheduled trigger wrappers ignore event object, and DRY_RUN does not suppress real email delivery', () => {
  const env = setupLiveWithTime('2026-12-01T17:15:00+05:30');
  const { ctx, ss, sentEmails, triggers, scriptProps, lockState } = env;

  // Trigger installation registers dedicated wrappers idempotently
  ctx.installTriggers();
  ctx.installTriggers();
  assert.equal(triggers.length, 2);
  assert.deepEqual(triggers.map((t) => t.getHandlerFunction()), ['scheduledRunSLAMonitor', 'scheduledGenerateCycles']);

  // Calling wrappers with GAS event object works without treating event as spreadsheet
  ctx.scheduledGenerateCycles({ triggerUid: 'trig-1' });

  // Run in DRY_RUN_MODE=TRUE -> logs DRY_RUN, does NOT set Manager_Alert_Sent='TRUE', sends 0 real emails
  ctx.setConfigValue(ss, 'DRY_RUN_MODE', 'TRUE');
  const dryRes = ctx.scheduledRunSLAMonitor({ triggerUid: 'trig-2' });
  assert.equal(dryRes.dryRun, true);
  assert.equal(dryRes.managerAlertsSent, 4);
  assert.equal(sentEmails.length, 0);

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const demoOverdue = ctx.readSheetObjects(tcSheet).filter((c) => c.Is_Demo === 'TRUE' && c.Status === 'OVERDUE');
  assert.ok(demoOverdue.every((c) => c.Manager_Alert_Sent === 'FALSE'));

  // Now switch to DRY_RUN_MODE=FALSE -> real alerts ARE sent (not suppressed by prior DRY_RUN)
  ctx.setConfigValue(ss, 'DRY_RUN_MODE', 'FALSE');
  const realRes = ctx.scheduledRunSLAMonitor({ triggerUid: 'trig-3' });
  assert.equal(realRes.dryRun, false);
  assert.equal(realRes.managerAlertsSent, 4);
  assert.equal(sentEmails.length, 4);

  // Uncertain delivery recovery: PropertiesService marker prevents duplicate resend
  const c0 = demoOverdue[0];
  assert.ok(scriptProps['SENT_MANAGER_ALERT_' + c0.Cycle_ID]);
  const dupCheck = ctx.sendEmailWithRetry_(ss, 'MANAGER_ALERT', c0, ['manager@allo.test'], 'Subj', 'Body', ctx.loadConfig(ss));
  assert.equal(dupCheck.recoveredFromProp, true);
  assert.equal(sentEmails.length, 4);
  assert.equal(lockState.nestedViolation, false);
});

test('Regression: Public sidebar entry points reject anonymous users by default and surface evidence sharing warnings', () => {
  const env = setupLiveWithTime('2026-12-01T12:00:00+05:30', 'system/anonymous');
  const { ctx, ss, setActiveUser, setShareShouldFail } = env;

  // Anonymous user blocked when ALLOW_UNAUTHENTICATED_EDIT_FALLBACK is FALSE
  ctx.generateCyclesForAllTasks();
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const cycleB = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  assert.throws(() => ctx.submitTicketCompletion(cycleB.Cycle_ID, 'TKT-9999'), /User identity unavailable/);

  // Even passing extra arguments to public submitTicketCompletion cannot spoof actorOverride
  assert.throws(() => ctx.submitTicketCompletion(cycleB.Cycle_ID, 'TKT-9999', 'employee.b@example.com', ss), /User identity unavailable/);

  // Evidence sharing failure is logged and surfaced
  setActiveUser('employee.a@example.com');
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  const dailyCycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');
  setShareShouldFail(true);
  const evRes = ctx.submitEvidenceCompletion({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'shot.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('png').toString('base64')
  });
  assert.match(evRes.sharingWarning, /Could not grant manager viewer access/);
  const audits = ctx.readSheetObjects(ss.getSheetByName('Audit_Log'));
  assert.ok(audits.some((a) => a.Action === 'EVIDENCE_SHARING_WARNING' && a.Target_ID === dailyCycle.Cycle_ID));
});

test('Regression: Sidebar data payloads convert Date cells to JSON-safe strings for google.script.run', () => {
  const env = setupLiveWithTime('2026-12-01T17:15:00+05:30', 'employee.a@example.com');
  const { ctx, ss } = env;
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const tmSheet = ss.getSheetByName('Task_Master');
  const task2 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-002');
  const task1 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-001');

  // Inject Date objects as Google Sheets getValues() would return
  const overdueRow = ctx.buildCycleObject(task2, '2026-12-01', ctx.loadConfig(ss), true);
  overdueRow.Cycle_ID = 'DEMO-DATE-OVERDUE-1';
  overdueRow.Status = 'OVERDUE';
  overdueRow.Due_Date = new Date(Date.UTC(2026, 11, 1, 0, 0, 0));
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, overdueRow);

  const evRow = ctx.buildCycleObject(task1, '2026-12-01', ctx.loadConfig(ss), true);
  evRow.Cycle_ID = 'DEMO-DATE-EV-1';
  evRow.Status = 'EVIDENCE_SUBMITTED';
  evRow.Due_Date = new Date(Date.UTC(2026, 11, 1, 0, 0, 0));
  evRow.Completed_At = new Date(Date.UTC(2026, 11, 1, 11, 0, 0));
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, evRow);

  const mgrData = ctx.getManagerSidebarData();
  assert.ok(mgrData.overdueQueue.length >= 1);
  assert.ok(mgrData.evidenceQueue.length >= 1);
  mgrData.overdueQueue.forEach((item) => {
    assert.equal(typeof item.dueDate, 'string');
    assert.equal(item.dueDate instanceof Date, false);
  });
  mgrData.evidenceQueue.forEach((item) => {
    assert.equal(typeof item.dueDate, 'string');
    assert.equal(typeof item.completedAt, 'string');
    assert.equal(item.dueDate instanceof Date, false);
    assert.equal(item.completedAt instanceof Date, false);
  });
  const mgrRoundTrip = JSON.parse(JSON.stringify(mgrData));
  assert.equal(mgrRoundTrip.overdueQueue.length, mgrData.overdueQueue.length);
  assert.equal(mgrRoundTrip.evidenceQueue.length, mgrData.evidenceQueue.length);
  assert.equal(mgrRoundTrip.overdueQueue[0].dueDate, '2026-12-01');
  assert.equal(mgrRoundTrip.evidenceQueue[0].completedAt, '2026-12-01T16:30:00+05:30');

  const empData = ctx.getEmployeeSidebarData('ALL');
  assert.ok(empData.cycles.length >= 1);
  empData.cycles.forEach((item) => {
    assert.equal(typeof item.dueDate, 'string');
    assert.equal(item.dueDate instanceof Date, false);
  });
  const empRoundTrip = JSON.parse(JSON.stringify(empData));
  assert.equal(empRoundTrip.cycles.length, empData.cycles.length);
  assert.equal(empRoundTrip.cycles[0].dueDate, '2026-12-01');
});

test('Regression: Advanced Drive API v3 upload works under drive.file scope without DriveApp.getFoldersByName', () => {
  const env = setupLiveWithTime('2026-12-01T12:00:00+05:30', 'employee.a@example.com');
  const { ctx, ss, driveFiles } = env;
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const dailyCycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');

  // Unsupported mime type rejected before upload
  assert.throws(() => ctx.submitEvidenceCompletion({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'bad.exe',
    mimeType: 'application/x-msdownload',
    base64Data: Buffer.from('exe').toString('base64')
  }), /Unsupported evidence file type/);

  const res = ctx.submitEvidenceCompletion({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'whatsapp_proof.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('valid-image-bytes').toString('base64')
  });
  assert.equal(res.ok, true);
  assert.equal(res.status, 'EVIDENCE_SUBMITTED');
  assert.match(res.evidenceUrl, /^https:\/\/drive\.google\.com\/file\/d\//);

  const stored = driveFiles[res.evidenceFileId];
  assert.ok(stored);
  assert.equal(stored.access, 'PRIVATE');
  assert.ok(stored.viewers.includes('manager@allo.test'));
});

test('Regression: Batched live test runner isolates runs, preserves live/manual demo data, resumes, and recovers from timeouts', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, sentEmails, scriptProps } = env;
  ctx.setConfigValue(ss, 'DEMO_MODE', 'FALSE');
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '');
  ctx.setConfigValue(ss, 'DRY_RUN_MODE', 'FALSE');

  // Seed a manual DEMO record that must NOT be deleted by live test batches
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const tmSheet = ss.getSheetByName('Task_Master');
  const task1 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-001');
  const manualDemo = ctx.buildCycleObject(task1, '2026-12-05', ctx.loadConfig(ss), true);
  manualDemo.Cycle_ID = 'DEMO-MANUAL-KEEP';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, manualDemo);

  const liveCountBefore = ctx.readSheetObjects(tcSheet).filter((c) => c.Is_Demo === 'FALSE').length;

  ctx.clearLiveTestResults();
  const b1 = ctx.runLiveTestBatch('BATCH_1', ss);
  assert.equal(b1.passed, true);
  assert.equal(b1.environment, 'LIVE_SHEET_DEMO_DRY_RUN');

  // Resumable runner runs only the remaining 3 batches
  const rem = ctx.runRemainingLiveTestBatches(ss);
  assert.equal(rem.executedThisRun, 3);
  assert.equal(rem.passedBatches, 4);

  // Calling again skips all 4 already-passed batches
  const rem2 = ctx.runRemainingLiveTestBatches(ss);
  assert.equal(rem2.executedThisRun, 0);

  // Zero real emails sent, config restored, live & manual demo records preserved
  assert.equal(sentEmails.length, 0);
  const cfgAfter = ctx.loadConfig(ss);
  assert.equal(cfgAfter.DEMO_MODE, 'FALSE');
  assert.equal(cfgAfter.DRY_RUN_MODE, 'FALSE');
  assert.equal(ctx.readSheetObjects(tcSheet).filter((c) => c.Is_Demo === 'FALSE').length, liveCountBefore);
  assert.ok(ctx.readSheetObjects(tcSheet).some((c) => c.Cycle_ID === 'DEMO-MANUAL-KEEP'));

  // Simulate timeout recovery without finally block
  const orphan = ctx.buildCycleObject(task1, '2026-12-01', ctx.loadConfig(ss), true);
  orphan.Cycle_ID = 'LTEST-CRASHED-TASK-001';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, orphan);
  ctx.setConfigValue(ss, 'DEMO_MODE', 'TRUE');
  ctx.setConfigValue(ss, 'DRY_RUN_MODE', 'TRUE');
  scriptProps.ALLOOPS_LIVE_TEST_SNAPSHOT = JSON.stringify({
    runId: 'LTEST-CRASHED',
    prevDemoMode: 'FALSE',
    prevSimNow: '',
    prevDryRun: 'FALSE'
  });

  const rec = ctx.recoverInterruptedLiveTest_(ss);
  assert.equal(rec.recovered, true);
  assert.equal(rec.deletedRows, 1);
  assert.equal(ctx.loadConfig(ss).DEMO_MODE, 'FALSE');
  assert.ok(!ctx.readSheetObjects(tcSheet).some((c) => c.Cycle_ID === 'LTEST-CRASHED-TASK-001'));
  assert.ok(ctx.readSheetObjects(tcSheet).some((c) => c.Cycle_ID === 'DEMO-MANUAL-KEEP'));
});

test('Regression: Task_Master Proof_Type sync updates eligible PENDING cycles, preserves historical/submitted/overdue cycles, and updates dashboard & sidebar', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const tmSheet = ss.getSheetByName('Task_Master');
  const task1 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-001');

  // Seed non-eligible cycles for TASK-001 that must NOT be altered
  const cOverdue = ctx.buildCycleObject(task1, '2026-11-28', ctx.loadConfig(ss), true);
  cOverdue.Cycle_ID = 'DEMO-TASK-001-OVERDUE';
  cOverdue.Status = 'OVERDUE';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, cOverdue);

  const cSubmitted = ctx.buildCycleObject(task1, '2026-11-29', ctx.loadConfig(ss), true);
  cSubmitted.Cycle_ID = 'DEMO-TASK-001-SUBMITTED';
  cSubmitted.Status = 'EVIDENCE_SUBMITTED';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, cSubmitted);

  // Unauthorized employee edit on Task_Master col 8 (Proof_Type) is reverted
  setActiveUser('employee.a@example.com');
  const proofCell = tmSheet.getRange(task1._rowIndex, 8);
  proofCell.setValue('SELF_CONFIRMATION');
  ctx.handleSheetEdit({ range: proofCell, oldValue: 'EVIDENCE_REQUIRED' }, ss);
  assert.equal(proofCell.getValue(), 'EVIDENCE_REQUIRED');

  // Authorized manager changes TASK-001 Proof_Type to SELF_CONFIRMATION via inline edit
  setActiveUser('manager@allo.test');
  proofCell.setValue('SELF_CONFIRMATION');
  ctx.handleSheetEdit({ range: proofCell, oldValue: 'EVIDENCE_REQUIRED' }, ss);

  const allAfter = ctx.readSheetObjects(tcSheet);
  const pendingAfter = allAfter.find((c) => c.Task_ID === 'TASK-001' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  assert.equal(pendingAfter.Proof_Type, 'SELF_CONFIRMATION');
  assert.equal(pendingAfter.Verification_Code, '');
  assert.equal(pendingAfter.Evidence_Review_Status, '');

  // Historical / non-eligible cycles preserved
  assert.equal(allAfter.find((c) => c.Cycle_ID === 'DEMO-TASK-001-OVERDUE').Proof_Type, 'EVIDENCE_REQUIRED');
  assert.equal(allAfter.find((c) => c.Cycle_ID === 'DEMO-TASK-001-SUBMITTED').Proof_Type, 'EVIDENCE_REQUIRED');

  // Audit_Log recorded sync & skip
  const audits = ctx.readSheetObjects(ss.getSheetByName('Audit_Log'));
  assert.ok(audits.some((a) => a.Action === 'CYCLE_PROOF_TYPE_SYNCED' && a.Target_ID === pendingAfter.Cycle_ID));
  assert.ok(audits.some((a) => a.Action === 'CYCLE_PROOF_TYPE_SKIPPED' && a.Target_ID === 'DEMO-TASK-001-OVERDUE'));

  // Sidebar reflects updated Proof_Type and employee can complete via SELF_CONFIRMATION
  const empSidebar = ctx.getEmployeeSidebarData('Employee A');
  const sidebarDaily = empSidebar.cycles.find((c) => c.cycleId === pendingAfter.Cycle_ID);
  assert.equal(sidebarDaily.proofType, 'SELF_CONFIRMATION');

  setActiveUser('employee.a@example.com');
  const comp = ctx.submitDailySelfConfirmation(pendingAfter.Cycle_ID);
  assert.equal(comp.status, 'COMPLETED');
});

test('Regression: Employee_Dashboard and Manager_Dashboard classify Due Today vs Upcoming consistently', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss } = env;
  ctx.generateCyclesForAllTasks();

  // Complete TASK-002 for 2026-12-01 so next cycle 2026-12-08 (Upcoming) is created
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const c2Today = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(c2Today.Cycle_ID, 'TKT-DASH-1', 'employee.b@example.com', ss));

  ctx.refreshEmployeeDashboard(ss);
  ctx.refreshManagerDashboard(ss);

  // Inspect Manager_Dashboard rows for Due Today vs Upcoming Deadlines
  const mgrSheet = ss.getSheetByName('Manager_Dashboard');
  const mgrValues = mgrSheet.getDataRange().getValues();
  let dueTodayIdx = -1;
  let upcomingIdx = -1;
  for (let r = 0; r < mgrValues.length; r++) {
    const first = String(mgrValues[r][0] || '');
    if (first.indexOf('Due Today (Pending Employee Action)') === 0) dueTodayIdx = r;
    if (first.indexOf('Upcoming Deadlines (Future Dates Only)') === 0) upcomingIdx = r;
  }
  assert.ok(dueTodayIdx > 0);
  assert.ok(upcomingIdx > dueTodayIdx);

  const dueTodayIds = [];
  for (let r = dueTodayIdx + 2; r < upcomingIdx; r++) {
    const cid = String(mgrValues[r][0] || '');
    if (cid && cid.indexOf('DEMO-') === 0) dueTodayIds.push(cid);
  }
  const upcomingIds = [];
  for (let r = upcomingIdx + 2; r < mgrValues.length; r++) {
    const cid = String(mgrValues[r][0] || '');
    if (cid && cid.indexOf('DEMO-') === 0) upcomingIds.push(cid);
  }

  // 2026-12-01 daily task is in Due Today on Manager_Dashboard, NOT in Upcoming Deadlines
  assert.ok(dueTodayIds.some((id) => id.includes('TASK-001-2026-12-01')));
  assert.ok(!upcomingIds.some((id) => id.includes('2026-12-01')));
  // Future 2026-12-08 cycle is in Upcoming Deadlines
  assert.ok(upcomingIds.some((id) => id.includes('TASK-002-2026-12-08')));
});

test('Regression: REQUIRE_EVIDENCE_ON_OVERDUE policy (TRUE/FALSE), checkbox removal, stale reject, no-downgrade, and full evidence lifecycle', () => {
  const env = setupLiveWithTime('2026-12-01T12:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  assert.equal(ctx.loadConfig(ss).REQUIRE_EVIDENCE_ON_OVERDUE, 'TRUE');

  // 1. TRUE: pending SELF_CONFIRMATION retains its checkbox
  ctx.generateCyclesForAllTasks();
  ctx.refreshEmployeeDashboard(ss);
  const empSheet = ss.getSheetByName('Employee_Dashboard');
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const dailyCycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');
  assert.equal(dailyCycle.Proof_Type, 'SELF_CONFIRMATION');
  assert.equal(dailyCycle.Original_Proof_Type, 'SELF_CONFIRMATION');

  const findEmpRow = (cid) => {
    for (let r = 6; r <= empSheet.getLastRow(); r++) {
      if (String(empSheet.getRange(r, 1).getValue()) === cid) return r;
    }
    return -1;
  };
  let rowDaily = findEmpRow(dailyCycle.Cycle_ID);
  assert.equal(empSheet.getRange(rowDaily, 9).hasCheckbox(), true);

  // 3. TRUE: stale checkbox completion AFTER 17:00 deadline (even before SLA monitor runs) is rejected by backend
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-01T17:05:00+05:30');
  setActiveUser('employee.a@example.com');
  assert.throws(() => ctx.submitDailySelfConfirmation(dailyCycle.Cycle_ID), /requires screenshot evidence/);

  // 2 & 7. Overdue SELF_CONFIRMATION upgraded to EVIDENCE_REQUIRED with deterministic code, Original_Proof_Type preserved, checkbox removed, dashboards & sidebars consistent
  const upgraded = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === dailyCycle.Cycle_ID);
  assert.equal(upgraded.Original_Proof_Type, 'SELF_CONFIRMATION');
  assert.equal(upgraded.Proof_Type, 'EVIDENCE_REQUIRED');
  assert.match(upgraded.Verification_Code, /^AO-[A-Z0-9]{6}$/);
  rowDaily = findEmpRow(dailyCycle.Cycle_ID);
  assert.equal(empSheet.getRange(rowDaily, 9).hasCheckbox(), false);
  assert.match(String(empSheet.getRange(rowDaily, 7).getValue()), /EVIDENCE_REQUIRED \(Code: AO-/);
  const empSidebar = ctx.getEmployeeSidebarData('Employee A').cycles.find((c) => c.cycleId === dailyCycle.Cycle_ID);
  assert.equal(empSidebar.proofType, 'EVIDENCE_REQUIRED');
  assert.equal(empSidebar.verificationCode, upgraded.Verification_Code);

  // 6. Repeated SLA runs do not create duplicate codes or duplicate upgrade events; TICKET_ID tasks unchanged
  ctx.runSLAMonitor(ss);
  ctx.runSLAMonitor(ss);
  const upgradedAfterSla = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === dailyCycle.Cycle_ID);
  assert.equal(upgradedAfterSla.Verification_Code, upgraded.Verification_Code);
  const upgradeAudits = ctx.readSheetObjects(ss.getSheetByName('Audit_Log')).filter(
    (a) => a.Action === 'OVERDUE_EVIDENCE_REQUIRED_UPGRADE' && a.Target_ID === dailyCycle.Cycle_ID
  );
  assert.equal(upgradeAudits.length, 1);
  const ticketCycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  assert.equal(ticketCycle.Proof_Type, 'TICKET_ID');

  // 8. Switching TRUE -> FALSE does NOT silently downgrade already-upgraded cycle (nor allow unauthorized edit)
  const cfgSheet = ss.getSheetByName('Configuration');
  let policyRow = -1;
  for (let r = 2; r <= cfgSheet.getLastRow(); r++) {
    if (String(cfgSheet.getRange(r, 1).getValue()) === 'REQUIRE_EVIDENCE_ON_OVERDUE') {
      policyRow = r;
      break;
    }
  }
  assert.ok(policyRow >= 2);
  // Unauthorized employee edit reverts
  cfgSheet.getRange(policyRow, 2).setValue('FALSE');
  ctx.handleSheetEdit({ range: cfgSheet.getRange(policyRow, 2), oldValue: 'TRUE' }, ss);
  assert.equal(cfgSheet.getRange(policyRow, 2).getValue(), 'TRUE');
  // Authorized manager switches to FALSE
  setActiveUser('manager@allo.test');
  cfgSheet.getRange(policyRow, 2).setValue('FALSE');
  ctx.handleSheetEdit({ range: cfgSheet.getRange(policyRow, 2), oldValue: 'TRUE' }, ss);
  assert.equal(ctx.loadConfig(ss).REQUIRE_EVIDENCE_ON_OVERDUE, 'FALSE');
  // Already-upgraded cycle still rejects self-confirmation!
  setActiveUser('employee.a@example.com');
  assert.throws(() => ctx.submitDailySelfConfirmation(dailyCycle.Cycle_ID), /requires screenshot evidence/);

  // 10. Evidence submission, manager rejection, resubmission, and approval work for upgraded overdue cycle
  const ev1 = ctx.submitEvidenceCompletion({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'overdue_v1.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('img1').toString('base64')
  });
  assert.equal(ev1.status, 'EVIDENCE_SUBMITTED'); // Not marked COMPLETED on upload!

  setActiveUser('manager@allo.test');
  const rej = ctx.reviewEvidence(dailyCycle.Cycle_ID, 'REJECT', 'Missing code in screenshot');
  assert.equal(rej.status, 'EVIDENCE_REJECTED');

  setActiveUser('employee.a@example.com');
  const ev2 = ctx.submitEvidenceCompletion({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'overdue_v2.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('img2').toString('base64')
  });
  assert.equal(ev2.status, 'EVIDENCE_SUBMITTED');

  setActiveUser('manager@allo.test');
  const app = ctx.reviewEvidence(dailyCycle.Cycle_ID, 'APPROVE', 'Verified code');
  assert.equal(app.status, 'EVIDENCE_VERIFIED');

  // 4 & 9. With REQUIRE_EVIDENCE_ON_OVERDUE=FALSE, a fresh overdue SELF_CONFIRMATION cycle (not upgraded) CAN be completed via checkbox, while completed cycle stays unchanged
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-02T17:15:00+05:30');
  ctx.generateCyclesForAllTasks();
  const nextDaily = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Due_Date === '2026-12-02' && c.Is_Demo === 'TRUE');
  ctx.runSLAMonitor(ss);
  const nextDailyAfterSla = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === nextDaily.Cycle_ID);
  assert.equal(nextDailyAfterSla.Status, 'OVERDUE');
  assert.equal(nextDailyAfterSla.Proof_Type, 'SELF_CONFIRMATION');

  setActiveUser('employee.a@example.com');
  const falseRes = ctx.submitDailySelfConfirmation(nextDaily.Cycle_ID);
  assert.equal(falseRes.status, 'COMPLETED');
  // Previously verified cycle remains EVIDENCE_VERIFIED
  assert.equal(ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === dailyCycle.Cycle_ID).Status, 'EVIDENCE_VERIFIED');
});
