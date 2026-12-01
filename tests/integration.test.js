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
  assert.equal(initialCycles.length, 2);
  assert.equal(initialCycles[0].Due_Date, '2026-12-01');
  assert.equal(initialCycles[1].Due_Date, '2026-12-08');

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

  // Employee B subsequently completes the overdue task (with Ticket ID + screenshot evidence under REQUIRE_EVIDENCE_ON_OVERDUE=TRUE) -> manager approves -> closes cycle
  const comp = ctx.withScriptLock(() => ctx.submitEvidenceCompletionInternal_({
    cycleId: cycleB.Cycle_ID,
    ticketId: 'TKT-LATE-200',
    fileName: 'late_portal_proof.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('late-proof').toString('base64')
  }, 'employee.b@example.com', ss));
  assert.equal(comp.status, 'EVIDENCE_SUBMITTED');
  const verified = ctx.withScriptLock(() => ctx.reviewEvidenceInternal_(cycleB.Cycle_ID, 'APPROVE', 'Verified', 'manager@allo.test', ss));
  assert.equal(verified.status, 'EVIDENCE_VERIFIED');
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

  // Duplicate completion attempt is blocked (using combined Ticket+Evidence for overdue task)
  const cycleB = ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).find((c) => c.Task_ID === 'TASK-002');
  ctx.withScriptLock(() => ctx.submitEvidenceCompletionInternal_({
    cycleId: cycleB.Cycle_ID,
    ticketId: 'TKT-ONCE-1',
    fileName: 'once.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('once').toString('base64')
  }, 'employee.b@example.com', ss));
  assert.throws(() => ctx.withScriptLock(() => ctx.submitEvidenceCompletionInternal_({
    cycleId: cycleB.Cycle_ID,
    ticketId: 'TKT-TWICE-2',
    fileName: 'twice.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('twice').toString('base64')
  }, 'employee.b@example.com', ss)));
});

test('Edge cases: Invalid Ticket ID, Unauthorized actions, MailApp retry, Lock contention, and Demo reset', () => {
  const env = setupLiveWithTime('2026-12-01T12:00:00+05:30');
  const { ctx, ss, sentEmails, setMailFailCount, setLockShouldFail } = env;
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const cycleB = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002');

  // Invalid Ticket ID (checked before deadline)
  assert.throws(() => ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, 'ab', 'employee.b@example.com', ss)), /Invalid Ticket ID/);
  assert.throws(() => ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(cycleB.Cycle_ID, '', 'employee.b@example.com', ss)), /Invalid Ticket ID/);

  // Advance past 17:00 deadline for SLA MailApp retry test
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-01T17:15:00+05:30');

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
  setActiveUser('manager@allo.test');
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  setActiveUser('employee.a@example.com');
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
  const env = setupLiveWithTime('2026-12-01T17:15:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  ctx.generateCyclesForAllTasks();
  setActiveUser('employee.a@example.com');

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

  setActiveUser('manager@allo.test');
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

  setActiveUser('employee.a@example.com');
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
  const env = setupLiveWithTime('2026-12-01T12:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, driveFiles, setActiveUser } = env;
  ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss);
  ctx.generateCyclesForAllTasks();
  setActiveUser('employee.a@example.com');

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
  let completedIdx = -1;
  for (let r = 0; r < mgrValues.length; r++) {
    const first = String(mgrValues[r][0] || '');
    if (first.indexOf('2. Pending / Active Tasks (Within Action Window)') === 0) dueTodayIdx = r;
    if (first.indexOf('3. Upcoming Scheduled Cycles (Before Action Window)') === 0) upcomingIdx = r;
    if (first.indexOf('4. Completed & Submitted Tasks') === 0) completedIdx = r;
  }
  assert.ok(dueTodayIdx > 0);
  assert.ok(upcomingIdx > dueTodayIdx);
  assert.ok(completedIdx > upcomingIdx);

  const dueTodayIds = [];
  for (let r = dueTodayIdx + 2; r < upcomingIdx; r++) {
    const cid = String(mgrValues[r][0] || '');
    if (cid && cid.indexOf('DEMO-') === 0) dueTodayIds.push(cid);
  }
  const upcomingIds = [];
  for (let r = upcomingIdx + 2; r < completedIdx; r++) {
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

test('Regression: Role-based UI & fail-closed authorization (Employee, Manager, Dual-Role, Unauthorized, Anonymous)', () => {
  const env = setupLiveWithTime('2026-12-01T12:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  ctx.generateCyclesForAllTasks();

  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // 1. Authorized Employee (Employee B)
  setActiveUser('employee.b@example.com');
  const empRole = ctx.getUserRoleContext('employee.b@example.com', ss);
  assert.equal(empRole.role, 'EMPLOYEE');
  const empMenu = ctx.buildRoleMenuDescriptor('employee.b@example.com', ss);
  assert.equal(empMenu.showEmployeeSidebar, true);
  assert.equal(empMenu.showManagerSidebar, false);
  assert.equal(empMenu.showAdminMenu, false);
  assert.equal(empMenu.showDemoMenu, false);

  // Employee Sidebar ignores client-supplied 'ALL' or 'Employee C' and returns only Employee B's tasks
  const empSidebar = ctx.getEmployeeSidebarData('ALL');
  assert.equal(empSidebar.role, 'EMPLOYEE');
  assert.ok(empSidebar.cycles.length >= 1);
  assert.ok(empSidebar.cycles.every((c) => c.assignedTo === 'Employee B'));

  // 6 & 7. Employee cannot complete another employee's task or invoke manager/admin actions
  const cycleC = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-003' && c.Is_Demo === 'TRUE');
  assert.throws(() => ctx.submitTicketCompletion(cycleC.Cycle_ID, 'TKT-CROSS-1'), /Unauthorized/);
  assert.throws(() => ctx.getManagerSidebarData(), /Unauthorized/);
  assert.throws(() => ctx.acknowledgeOverdueCycle(cycleC.Cycle_ID, 'ack', 'act'), /Unauthorized/);
  assert.throws(() => ctx.reviewEvidence(cycleC.Cycle_ID, 'APPROVE', 'ok'), /Unauthorized/);
  assert.throws(() => ctx.syncEmployeeAssignments(), /Unauthorized/);
  assert.throws(() => ctx.syncProofTypeChanges(), /Unauthorized/);
  assert.throws(() => ctx.inspectAndRepairDeadlines(false), /Unauthorized/);

  // Employee edit on Task_Master Task_Name (col 2) reverts
  const tmNameCell = tmSheet.getRange(2, 2);
  const origName = tmNameCell.getValue();
  tmNameCell.setValue('Tampered Task');
  ctx.handleSheetEdit({ range: tmNameCell, oldValue: origName }, ss);
  assert.equal(tmNameCell.getValue(), origName);

  // 3. Unauthorized account access
  setActiveUser('stranger@example.com');
  const strRole = ctx.getUserRoleContext('stranger@example.com', ss);
  assert.equal(strRole.role, 'UNAUTHORIZED');
  assert.equal(ctx.buildRoleMenuDescriptor('stranger@example.com', ss).showManagerSidebar, false);
  assert.throws(() => ctx.getEmployeeSidebarData('ALL'), /Access denied/);
  assert.throws(() => ctx.getManagerSidebarData(), /Unauthorized/);

  // 4. Unavailable user identity (fail-closed, never treated as manager)
  setActiveUser('system/anonymous');
  const anonRole = ctx.getUserRoleContext('system/anonymous', ss);
  assert.equal(anonRole.role, 'UNAUTHENTICATED');
  assert.equal(anonRole.isManager, false);
  const anonMenu = ctx.buildRoleMenuDescriptor('system/anonymous', ss);
  assert.equal(anonMenu.showManagerSidebar, false);
  assert.equal(anonMenu.showAdminMenu, false);
  assert.equal(anonMenu.showDemoMenu, false);
  assert.throws(() => ctx.getEmployeeSidebarData('ALL'), /User identity unavailable/);
  assert.throws(() => ctx.getManagerSidebarData(), /User identity unavailable/);

  // 2 & 5. Dual-role user (manager@allo.test also assigned TASK-005)
  tmSheet.appendRow([
    'TASK-005', 'Manager Ops Check', 'Manager User', 'manager@allo.test',
    'WORKING_DAILY', '1', 'FIXED_SCHEDULE', 'SELF_CONFIRMATION', '', '17:00', true, '', '', ''
  ]);
  setActiveUser('manager@allo.test');
  ctx.generateCyclesForAllTasks();
  const dualRole = ctx.getUserRoleContext('manager@allo.test', ss);
  assert.equal(dualRole.role, 'DUAL');
  assert.equal(dualRole.isManager, true);
  assert.equal(dualRole.isEmployee, true);
  assert.equal(dualRole.isDualRole, true);
  assert.equal(ctx.buildRoleMenuDescriptor('manager@allo.test', ss).showManagerSidebar, true);
  assert.ok(ctx.getManagerSidebarData().overdueQueue !== undefined);

  // Dual-role user CAN complete own TASK-005, CANNOT complete Employee B's TASK-002
  const cycleMgr = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-005' && c.Is_Demo === 'TRUE');
  const cycleB = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  assert.equal(ctx.submitDailySelfConfirmation(cycleMgr.Cycle_ID).status, 'COMPLETED');
  assert.throws(() => ctx.submitTicketCompletion(cycleB.Cycle_ID, 'TKT-MGR-SPOOF'), /Unauthorized/);
});

test('Regression: migrateMissingConfig appends REQUIRE_EVIDENCE_ON_OVERDUE with TRUE/FALSE dropdown and preserves existing data', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  ctx.setConfigValue(ss, 'EVIDENCE_FOLDER_ID', 'folder-custom-123');
  ctx.setConfigValue(ss, 'MANAGER_EMAIL', 'manager@allo.test');

  // Simulate an older live sheet where REQUIRE_EVIDENCE_ON_OVERDUE row was not present
  const cfgSheet = ss.getSheetByName('Configuration');
  const cfgValues = cfgSheet.getDataRange().getValues();
  for (let r = cfgValues.length - 1; r >= 1; r--) {
    if (String(cfgValues[r][0]) === 'REQUIRE_EVIDENCE_ON_OVERDUE') {
      cfgSheet.deleteRow(r + 1);
    }
  }
  assert.ok(!ctx.readSheetObjects(cfgSheet).some((c) => c.Config_Key === 'REQUIRE_EVIDENCE_ON_OVERDUE'));

  // Unauthorized employee cannot run migration
  setActiveUser('employee.b@example.com');
  assert.throws(() => ctx.migrateMissingConfig(), /Unauthorized/);

  // Authorized manager runs migration
  setActiveUser('manager@allo.test');
  const res = ctx.migrateMissingConfig();
  assert.equal(res.ok, true);
  assert.deepEqual(JSON.parse(JSON.stringify(res.addedKeys)), ['REQUIRE_EVIDENCE_ON_OVERDUE']);

  const cfgAfter = ctx.loadConfig(ss);
  assert.equal(cfgAfter.REQUIRE_EVIDENCE_ON_OVERDUE, 'TRUE');
  assert.equal(cfgAfter.EVIDENCE_FOLDER_ID, 'folder-custom-123');
  assert.equal(cfgAfter.MANAGER_EMAIL, 'manager@allo.test');

  // Verify TRUE/FALSE dropdown validation applied
  const rowsAfter = cfgSheet.getDataRange().getValues();
  const reqRowIdx = rowsAfter.findIndex((r) => String(r[0]) === 'REQUIRE_EVIDENCE_ON_OVERDUE') + 1;
  assert.ok(reqRowIdx >= 2);
  const validation = cfgSheet.getRange(reqRowIdx, 2).getDataValidation();
  assert.deepEqual(JSON.parse(JSON.stringify(validation.values)), ['TRUE', 'FALSE']);

  // Idempotent second run adds 0 keys
  const res2 = ctx.migrateMissingConfig();
  assert.equal(res2.addedKeys.length, 0);
});

test('Regression: Overdue TICKET_ID policy (TRUE/FALSE), Ticket-only rejection, combined Ticket+Evidence sidebar submission, reject/approve, and no-downgrade', () => {
  const env = setupLiveWithTime('2026-12-01T12:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const cycleB = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE');
  const cycleC = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-003' && c.Is_Demo === 'TRUE');

  // Pending TICKET_ID before 17:00 allows Ticket-ID-only completion
  setActiveUser('employee.c@example.com');
  const pendingC = ctx.submitTicketCompletion(cycleC.Cycle_ID, 'TKT-ONTIME-1');
  assert.equal(pendingC.status, 'COMPLETED');

  // Advance past 17:00 deadline (even before SLA monitor runs!) -> stale Ticket-ID-only submission for TASK-002 is REJECTED
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-01T17:10:00+05:30');
  setActiveUser('employee.b@example.com');
  assert.throws(
    () => ctx.submitTicketCompletion(cycleB.Cycle_ID, 'TKT-STALE-ONLY'),
    /requires BOTH a valid Ticket ID and screenshot evidence/
  );

  // Verify Original_Proof_Type preserved, Overdue_Evidence_Required='TRUE', Verification_Code generated, and dashboards/sidebar agree
  const upgradedB = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === cycleB.Cycle_ID);
  assert.equal(upgradedB.Original_Proof_Type, 'TICKET_ID');
  assert.equal(upgradedB.Proof_Type, 'TICKET_ID');
  assert.equal(upgradedB.Overdue_Evidence_Required, 'TRUE');
  assert.match(upgradedB.Verification_Code, /^AO-[A-Z0-9]{6}$/);

  const empSidebarB = ctx.getEmployeeSidebarData('Employee B').cycles.find((c) => c.cycleId === cycleB.Cycle_ID);
  assert.equal(empSidebarB.proofType, 'TICKET_ID_AND_EVIDENCE');
  assert.equal(empSidebarB.verificationCode, upgradedB.Verification_Code);

  // Repeated SLA monitor runs do not duplicate codes or upgrade events, and preserve manager ack/escalation
  ctx.runSLAMonitor(ss);
  ctx.runSLAMonitor(ss);
  const upgradeLogs = ctx.readSheetObjects(ss.getSheetByName('Audit_Log')).filter(
    (a) => a.Action === 'OVERDUE_EVIDENCE_REQUIRED_UPGRADE' && a.Target_ID === cycleB.Cycle_ID
  );
  assert.equal(upgradeLogs.length, 1);

  // Switching TRUE -> FALSE does NOT silently downgrade already-upgraded cycleB
  ctx.setConfigValue(ss, 'REQUIRE_EVIDENCE_ON_OVERDUE', 'FALSE');
  assert.throws(
    () => ctx.submitTicketCompletion(cycleB.Cycle_ID, 'TKT-BYPASS-ATTEMPT'),
    /requires BOTH a valid Ticket ID and screenshot evidence/
  );

  // Invalid Ticket ID is rejected BEFORE evidence upload
  assert.throws(() => ctx.submitEvidenceCompletion({
    cycleId: cycleB.Cycle_ID,
    ticketId: 'ab',
    fileName: 'proof.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('img').toString('base64')
  }), /Invalid Ticket ID/);

  // Combined Ticket ID + Screenshot Evidence submission succeeds -> EVIDENCE_SUBMITTED (not COMPLETED)
  const sub1 = ctx.submitEvidenceCompletion({
    cycleId: cycleB.Cycle_ID,
    ticketId: 'TKT-OVERDUE-77',
    fileName: 'portal_ev1.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('img1').toString('base64')
  });
  assert.equal(sub1.status, 'EVIDENCE_SUBMITTED');

  // Manager rejects -> EVIDENCE_REJECTED -> Employee resubmits -> Manager approves -> EVIDENCE_VERIFIED
  setActiveUser('manager@allo.test');
  const mgrSide = ctx.getManagerSidebarData();
  assert.equal(mgrSide.evidenceQueue.find((e) => e.cycleId === cycleB.Cycle_ID).ticketId, 'TKT-OVERDUE-77');
  assert.equal(ctx.reviewEvidence(cycleB.Cycle_ID, 'REJECT', 'Blur screenshot').status, 'EVIDENCE_REJECTED');

  setActiveUser('employee.b@example.com');
  const sub2 = ctx.submitEvidenceCompletion({
    cycleId: cycleB.Cycle_ID,
    ticketId: 'TKT-OVERDUE-77',
    fileName: 'portal_ev2.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('img2').toString('base64')
  });
  assert.equal(sub2.status, 'EVIDENCE_SUBMITTED');

  setActiveUser('manager@allo.test');
  const app = ctx.reviewEvidence(cycleB.Cycle_ID, 'APPROVE', 'Ticket and code verified');
  assert.equal(app.status, 'EVIDENCE_VERIFIED');

  // With REQUIRE_EVIDENCE_ON_OVERDUE=FALSE, a fresh overdue TICKET_ID cycle (not previously upgraded) CAN be completed with Ticket ID only
  const task4 = ctx.readSheetObjects(ss.getSheetByName('Task_Master')).find((t) => t.Task_ID === 'TASK-004');
  const freshOverdue = ctx.buildCycleObject(task4, '2026-11-25', ctx.loadConfig(ss), true);
  freshOverdue.Cycle_ID = 'DEMO-TASK-004-FRESH-OVERDUE';
  freshOverdue.Status = 'OVERDUE';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, freshOverdue);
  setActiveUser('employee.d@example.com');
  const dRes = ctx.submitTicketCompletion(freshOverdue.Cycle_ID, 'TKT-FALSE-OK');
  assert.equal(dRes.status, 'COMPLETED');
  // Previously completed cycleC remains COMPLETED
  assert.equal(ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === cycleC.Cycle_ID).Status, 'COMPLETED');
});

test('Regression: Task_Master Created_At/Updated_At lifecycle, timestamp protection, paste, and no-fabrication', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // 1. New valid task creation populates Created_At and Updated_At using real system time (not 2026-12-01 simulated time)
  const newRow = tmSheet.getLastRow() + 1;
  tmSheet.getRange(newRow, 1, 1, 12).setValues([[
    'TASK-006', 'New Ops Check', 'Employee E', 'employee.e@example.com',
    'INTERVAL_DAYS', '7', 'FIXED_SCHEDULE', 'TICKET_ID', '', '17:00', true, 'Initial note'
  ]]);
  ctx.handleSheetEdit({ range: tmSheet.getRange(newRow, 1, 1, 12) }, ss);

  const createdVal = String(tmSheet.getRange(newRow, 13).getValue());
  const updatedVal = String(tmSheet.getRange(newRow, 14).getValue());
  assert.ok(createdVal.length > 0);
  assert.equal(createdVal, updatedVal);

  // 2. Manual modification of Created_At / Updated_At is blocked & reverted
  tmSheet.getRange(newRow, 13).setValue('1999-01-01T00:00:00+05:30');
  ctx.handleSheetEdit({ range: tmSheet.getRange(newRow, 13), oldValue: createdVal }, ss);
  assert.equal(tmSheet.getRange(newRow, 13).getValue(), createdVal);

  // 3. Unchanged edit and unauthorized edit do NOT change Updated_At
  const notesCell = tmSheet.getRange(newRow, 12);
  ctx.handleSheetEdit({ range: notesCell, oldValue: 'Initial note', value: 'Initial note' }, ss);
  assert.equal(tmSheet.getRange(newRow, 14).getValue(), updatedVal);

  setActiveUser('employee.b@example.com');
  notesCell.setValue('Unauthorized note');
  ctx.handleSheetEdit({ range: notesCell, oldValue: 'Initial note', value: 'Unauthorized note' }, ss);
  assert.equal(notesCell.getValue(), 'Initial note');
  assert.equal(tmSheet.getRange(newRow, 14).getValue(), updatedVal);

  // 4. Existing historical task with missing Created_At (has prior cycles) does NOT fabricate Created_At
  setActiveUser('manager@allo.test');
  ctx.generateCyclesForAllTasks();
  const task2 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-002');
  tmSheet.getRange(task2._rowIndex, 13).setValue(''); // Clear Created_At on existing task with cycles
  const emailCell = tmSheet.getRange(task2._rowIndex, 4);
  const oldEmail = emailCell.getValue();
  emailCell.setValue('employee.b.new@example.com');
  ctx.handleSheetEdit({ range: emailCell, oldValue: oldEmail, value: 'employee.b.new@example.com' }, ss);
  assert.equal(tmSheet.getRange(task2._rowIndex, 13).getValue(), ''); // Not fabricated!
  assert.ok(String(tmSheet.getRange(task2._rowIndex, 14).getValue()).length > 0);
});

test('Regression: Recurrence configuration sync reconciles untouched future PENDING cycles and preserves completed/overdue/submitted', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // Create TASK-005 with Recurrence_Days = 152
  const r5 = tmSheet.getLastRow() + 1;
  tmSheet.getRange(r5, 1, 1, 14).setValues([[
    'TASK-005', 'Long Interval Check', 'Employee E', 'employee.e@example.com',
    'INTERVAL_DAYS', '152', 'FIXED_SCHEDULE', 'TICKET_ID', '', '17:00', true, '', '', ''
  ]]);
  ctx.generateCyclesForAllTasks();

  // Complete initial 2026-12-01 cycle -> next cycle generated 152 days out (2027-05-02 -> Mon 2027-05-03)
  const c5First = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-005' && c.Is_Demo === 'TRUE');
  setActiveUser('employee.e@example.com');
  ctx.submitTicketCompletion(c5First.Cycle_ID, 'TKT-5001');
  setActiveUser('manager@allo.test');
  const futureBefore = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-005' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  assert.ok(futureBefore.Due_Date > '2027-01-01');

  // Change Recurrence_Days back to 1 via Task_Master edit -> future PENDING cycle reconciles to 2026-12-02
  const daysCell = tmSheet.getRange(r5, 6);
  daysCell.setValue('1');
  ctx.handleSheetEdit({ range: daysCell, oldValue: '152', value: '1' }, ss);

  const c5Cycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-005' && c.Is_Demo === 'TRUE');
  assert.equal(c5Cycles.length, 2); // No duplicates!
  assert.equal(c5Cycles[0].Status, 'COMPLETED'); // Completed preserved!
  assert.equal(c5Cycles[1].Status, 'PENDING');
  assert.equal(c5Cycles[1].Due_Date, '2026-12-02');
});

test('Regression: COMPLETION_BASED recurrence initiates next cycle ONLY on manager approval (EVIDENCE_VERIFIED), not submission or rejection', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  const r7 = tmSheet.getLastRow() + 1;
  tmSheet.getRange(r7, 1, 1, 14).setValues([[
    'TASK-007', 'Completion Based Evidence', 'Employee A', 'employee.a@example.com',
    'INTERVAL_DAYS', '7', 'COMPLETION_BASED', 'EVIDENCE_REQUIRED', '', '17:00', true, '', '', ''
  ]]);
  ctx.generateCyclesForAllTasks();

  const c1 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-007' && c.Is_Demo === 'TRUE');
  assert.equal(c1.Due_Date, '2026-12-01');

  // Employee submits evidence 2 days late (2026-12-03) -> EVIDENCE_SUBMITTED must NOT create next cycle
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-03T12:00:00+05:30');
  setActiveUser('employee.a@example.com');
  ctx.submitEvidenceCompletion({
    cycleId: c1.Cycle_ID,
    fileName: 'cb_v1.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('v1').toString('base64')
  });
  assert.equal(ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-007' && c.Is_Demo === 'TRUE').length, 1);

  // Manager rejects (2026-12-03) -> EVIDENCE_REJECTED must NOT create next cycle
  setActiveUser('manager@allo.test');
  ctx.reviewEvidence(c1.Cycle_ID, 'REJECT', 'Unclear code');
  assert.equal(ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-007' && c.Is_Demo === 'TRUE').length, 1);

  // Employee resubmits and Manager approves on 2026-12-04 -> Completed_At = 2026-12-04 and next cycle = 2026-12-11 (2026-12-04 + 7 days)
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-04T14:00:00+05:30');
  setActiveUser('employee.a@example.com');
  ctx.submitEvidenceCompletion({
    cycleId: c1.Cycle_ID,
    fileName: 'cb_v2.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('v2').toString('base64')
  });
  setActiveUser('manager@allo.test');
  const app = ctx.reviewEvidence(c1.Cycle_ID, 'APPROVE', 'Approved');
  assert.equal(app.status, 'EVIDENCE_VERIFIED');

  const task7Cycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-007' && c.Is_Demo === 'TRUE');
  assert.equal(task7Cycles.length, 2);
  assert.equal(task7Cycles[0].Completed_At, '2026-12-04T14:00:00+05:30');
  assert.equal(task7Cycles[1].Due_Date, '2026-12-11');
});

test('Regression: Initial_Due_Date validation, future anchor, non-actionable before due date, working days/holidays, FIXED vs COMPLETION_BASED, and safe updates', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // Verify col 15 has DATE validation
  assert.equal(tmSheet.getRange(1, 15).getValue(), 'Initial_Due_Date');
  assert.equal(tmSheet.getRange(2, 15).getDataValidation().type, 'DATE');

  // Configure holiday 2026-12-07 (Mon)
  ctx.setConfigValue(ss, 'HOLIDAYS', '2026-12-07');

  // 1. Future Initial_Due_Date (2026-12-10) on FIXED_SCHEDULE 7-day task
  const r8 = tmSheet.getLastRow() + 1;
  tmSheet.getRange(r8, 1, 1, 15).setValues([[
    'TASK-008', 'Future Fixed Task', 'Employee B', 'employee.b@example.com',
    'INTERVAL_DAYS', '7', 'FIXED_SCHEDULE', 'TICKET_ID', '', '17:00', true, '', '', '', '2026-12-10'
  ]]);
  ctx.handleSheetEdit({ range: tmSheet.getRange(r8, 1, 1, 15) }, ss);
  // Created_At is real system time, independent of 2026-12-10
  assert.ok(String(tmSheet.getRange(r8, 13).getValue()).indexOf('2026-12-10') === -1);

  // 2. Weekend + Holiday Initial_Due_Date (Sat 2026-12-05 -> skips Sun 06 & Holiday Mon 07 -> Tue 2026-12-08) on COMPLETION_BASED 7-day task
  const r9 = tmSheet.getLastRow() + 1;
  tmSheet.getRange(r9, 1, 1, 15).setValues([[
    'TASK-009', 'Future Completion Based', 'Employee C', 'employee.c@example.com',
    'INTERVAL_DAYS', '7', 'COMPLETION_BASED', 'TICKET_ID', '', '17:00', true, '', '', '',
    new Date(Date.UTC(2026, 11, 5, 0, 0, 0))
  ]]);

  ctx.generateCyclesForAllTasks();
  const c8 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-008' && c.Is_Demo === 'TRUE');
  const c9 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-009' && c.Is_Demo === 'TRUE');
  assert.equal(c8.Due_Date, '2026-12-10');
  assert.equal(c9.Due_Date, '2026-12-08');

  // Not actionable before initial due date (today is 2026-12-01)
  setActiveUser('employee.b@example.com');
  assert.ok(!ctx.getEmployeeSidebarData('Employee B').cycles.some((c) => c.cycleId === c8.Cycle_ID));
  ctx.runSLAMonitor(ss);
  assert.equal(ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === c8.Cycle_ID).Status, 'PENDING');

  // Changing Initial_Due_Date on untouched future cycle reconciles safely without duplicates
  setActiveUser('manager@allo.test');
  const initCell8 = tmSheet.getRange(r8, 15);
  initCell8.setValue('2026-12-11');
  ctx.handleSheetEdit({ range: initCell8, oldValue: '2026-12-10', value: '2026-12-11' }, ss);
  const c8List = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-008' && c.Is_Demo === 'TRUE');
  assert.equal(c8List.length, 1);
  assert.equal(c8List[0].Due_Date, '2026-12-11');

  // Invalid Initial_Due_Date edit reverts
  initCell8.setValue('not-a-date');
  ctx.handleSheetEdit({ range: initCell8, oldValue: '2026-12-11', value: 'not-a-date' }, ss);
  assert.equal(initCell8.getValue(), '2026-12-11');

  // Advance to 2026-12-12 (late completion with REQUIRE_EVIDENCE_ON_OVERDUE=FALSE) and complete both:
  // FIXED_SCHEDULE (due 2026-12-11 + 7 = 2026-12-18) vs COMPLETION_BASED (completed 2026-12-12 + 7 = 2026-12-19 Sat -> Mon 2026-12-21)
  ctx.setConfigValue(ss, 'REQUIRE_EVIDENCE_ON_OVERDUE', 'FALSE');
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-12T10:00:00+05:30');
  setActiveUser('employee.b@example.com');
  ctx.submitTicketCompletion(c8List[0].Cycle_ID, 'TKT-INIT-8');
  setActiveUser('employee.c@example.com');
  ctx.submitTicketCompletion(c9.Cycle_ID, 'TKT-INIT-9');

  const c8Next = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-008' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  const c9Next = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-009' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  assert.equal(c8Next.Due_Date, '2026-12-18');
  assert.equal(c9Next.Due_Date, '2026-12-21');
});

test('Regression: Boolean Configuration edits (REQUIRE_EVIDENCE_ON_OVERDUE, DRY_RUN_MODE, DEMO_MODE, ALLOW_UNAUTHENTICATED_EDIT_FALLBACK) handle Boolean false/true and string FALSE/TRUE', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss } = env;
  const cfgSheet = ss.getSheetByName('Configuration');

  const findCfgRow = (key) => {
    const vals = cfgSheet.getDataRange().getValues();
    for (let r = 1; r < vals.length; r++) {
      if (String(vals[r][0]) === key) return r + 1;
    }
    return -1;
  };

  ['REQUIRE_EVIDENCE_ON_OVERDUE', 'DRY_RUN_MODE', 'DEMO_MODE', 'ALLOW_UNAUTHENTICATED_EDIT_FALLBACK'].forEach((key) => {
    const r = findCfgRow(key);
    assert.ok(r >= 2);
    const cell = cfgSheet.getRange(r, 2);

    // Simulate Google Sheets coercing dropdown FALSE to JS Boolean false
    cell.setValue(false);
    ctx.handleSheetEdit({ range: cell, oldValue: 'TRUE' }, ss);
    assert.equal(cell.getValue(), 'FALSE');
    assert.equal(ctx.loadConfig(ss)[key], 'FALSE');

    // Simulate JS Boolean true -> 'TRUE'
    cell.setValue(true);
    ctx.handleSheetEdit({ range: cell, oldValue: 'FALSE' }, ss);
    assert.equal(cell.getValue(), 'TRUE');
    assert.equal(ctx.loadConfig(ss)[key], 'TRUE');

    // String 'false' -> 'FALSE'
    cell.setValue('false');
    ctx.handleSheetEdit({ range: cell, oldValue: 'TRUE' }, ss);
    assert.equal(cell.getValue(), 'FALSE');

    // Genuinely invalid value is rejected & reverted
    cell.setValue('INVALID_BOOL');
    ctx.handleSheetEdit({ range: cell, oldValue: 'FALSE' }, ss);
    assert.equal(cell.getValue(), 'FALSE');
  });

  // Also verify loadConfig returns 'FALSE' even if a cell directly contains raw JS Boolean false
  const reqRow = findCfgRow('REQUIRE_EVIDENCE_ON_OVERDUE');
  cfgSheet.getRange(reqRow, 2).setValue(false);
  assert.equal(ctx.loadConfig(ss).REQUIRE_EVIDENCE_ON_OVERDUE, 'FALSE');
});

test('Regression: Action_Window_Days & Available_From across 1/7/15/30-day tasks, early completion, exact deadline boundary, and overlap prevention', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');
  ctx.generateCyclesForAllTasks();

  // Verify initial cycles have Available_From persisted
  const cDaily = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');
  assert.equal(cDaily.Available_From, '2026-12-01');

  // Complete 1-day, 7-day, 15-day, and 30-day tasks on 2026-12-01 -> verify next cycles' Available_From
  setActiveUser('employee.a@example.com');
  ctx.submitDailySelfConfirmation(cDaily.Cycle_ID);
  setActiveUser('employee.b@example.com');
  ctx.submitTicketCompletion(ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Is_Demo === 'TRUE').Cycle_ID, 'TKT-W7-1');
  setActiveUser('employee.c@example.com');
  ctx.submitTicketCompletion(ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-003' && c.Is_Demo === 'TRUE').Cycle_ID, 'TKT-W15-1');
  setActiveUser('employee.d@example.com');
  ctx.submitTicketCompletion(ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-004' && c.Is_Demo === 'TRUE').Cycle_ID, 'TKT-W30-1');

  const next1 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  const next7 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  const next15 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-003' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  const next30 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-004' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');

  assert.equal(next1.Due_Date, '2026-12-02');
  assert.equal(next1.Available_From, '2026-12-02');
  assert.equal(next7.Due_Date, '2026-12-08');
  assert.equal(next7.Available_From, '2026-12-01');
  assert.equal(next15.Due_Date, '2026-12-16');
  assert.equal(next15.Available_From, '2026-12-01');
  assert.equal(next30.Due_Date, '2026-12-31');
  assert.equal(next30.Available_From, '2026-12-01');

  // On 2026-12-01 10:00 (before prev cycle 17:00 deadline), backend rejects early completion for UPCOMING next7
  setActiveUser('employee.b@example.com');
  assert.throws(() => ctx.submitTicketCompletion(next7.Cycle_ID, 'TKT-TOO-EARLY'), /UPCOMING and not actionable until 2026-12-01T17:00:00/);

  // Advance to 2026-12-05 (inside 7-day action window, before 2026-12-08 deadline):
  // next7 is actionable in EmployeeSidebar & Manager_Dashboard, and early completion succeeds with Ticket ID only!
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-05T11:00:00+05:30');
  assert.ok(ctx.getEmployeeSidebarData('Employee B').cycles.some((c) => c.cycleId === next7.Cycle_ID));
  assert.equal(ctx.classifyCycleForDashboard(next7, new Date('2026-12-05T11:00:00+05:30')), 'PENDING');
  const earlyRes = ctx.submitTicketCompletion(next7.Cycle_ID, 'TKT-EARLY-5');
  assert.equal(earlyRes.status, 'COMPLETED');

  // Exact deadline boundary on 2026-12-02 daily task: 17:00:00 is DUE_TODAY (not OVERDUE); 17:00:01 is OVERDUE
  assert.equal(ctx.classifyCycleForDashboard(next1, new Date('2026-12-02T17:00:00+05:30')), 'DUE_TODAY');
  assert.equal(ctx.classifyCycleForDashboard(next1, new Date('2026-12-02T17:00:01+05:30')), 'OVERDUE');

  // Overlapping window prevention: 7-day FIXED_SCHEDULE task with Action_Window_Days=10 clamps next Available_From to prevDue (2026-12-08)
  const task2 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-002');
  task2.Action_Window_Days = '10';
  ctx.writeSheetRowByIndex(tmSheet, ctx.HEADERS.TASK_MASTER, task2._rowIndex, task2);
  ctx.withScriptLock(() => ctx.syncRecurrenceConfigChangesInternal_('manager@allo.test', ss, 'TASK-002'));
  const next7After = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Status === 'PENDING' && c.Is_Demo === 'TRUE');
  assert.equal(next7After.Due_Date, '2026-12-15');
  assert.equal(next7After.Available_From, '2026-12-08'); // Clamped to 2026-12-08, not 2026-12-05!

  // Repeated SLA monitor runs do not duplicate cycles
  ctx.runSLAMonitor(ss);
  const countAfterFirstSla = ctx.readSheetObjects(tcSheet).length;
  ctx.runSLAMonitor(ss);
  assert.equal(ctx.readSheetObjects(tcSheet).length, countAfterFirstSla);
});

test('Regression: FIXED_SCHEDULE catch-up, multiple overdue cycles, daily next working-day UPCOMING visibility, weekends/holidays, and idempotency', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss } = env;

  // Configure Friday 2026-12-04 as a holiday? No, let's configure Monday 2026-12-07 as a holiday to test weekend + holiday skipping
  ctx.setConfigValue(ss, 'HOLIDAYS', '2026-12-07');

  // Generate on Tuesday 2026-12-01: TASK-001 (WORKING_DAILY) gets 2026-12-01 (active) + 2026-12-02 (UPCOMING)
  ctx.generateCyclesForAllTasks();
  const tcSheet = ss.getSheetByName('Task_Cycles');
  let t1Cycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');
  assert.equal(t1Cycles.length, 2);
  assert.equal(t1Cycles[0].Due_Date, '2026-12-01');
  assert.equal(t1Cycles[1].Due_Date, '2026-12-02');
  assert.equal(ctx.classifyCycleForDashboard(t1Cycles[1], new Date('2026-12-01T10:00:00+05:30')), 'UPCOMING');

  // Advance simulated clock to Friday 2026-12-04 18:00 IST WITHOUT completing 12-01, 12-02, 12-03, or 12-04!
  // Multiple overdue cycles must NOT block catching up missed cycles OR generating next working-day UPCOMING cycle (2026-12-08, skipping Sat 12-05, Sun 12-06, Holiday 12-07)
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-04T18:00:00+05:30');
  ctx.runSLAMonitor(ss);
  ctx.generateCyclesForAllTasks();
  ctx.generateCyclesForAllTasks(); // Repeated call must remain idempotent

  t1Cycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');
  const dueDates = t1Cycles.map((c) => c.Due_Date);
  assert.deepEqual(
    JSON.parse(JSON.stringify(dueDates)),
    ['2026-12-01', '2026-12-02', '2026-12-03', '2026-12-04', '2026-12-08']
  );

  // First 4 are OVERDUE (since 12-04 18:00 > 17:00), and 2026-12-08 is UPCOMING
  const nowFriEve = new Date('2026-12-04T18:00:00+05:30');
  assert.equal(ctx.classifyCycleForDashboard(t1Cycles[0], nowFriEve), 'OVERDUE');
  assert.equal(ctx.classifyCycleForDashboard(t1Cycles[3], nowFriEve), 'OVERDUE');
  assert.equal(ctx.classifyCycleForDashboard(t1Cycles[4], nowFriEve), 'UPCOMING');

  // Early completion of FIXED_SCHEDULE 7-day task (TASK-002) on 2026-12-05 does not shift next fixed deadline (still 2026-12-15)
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-05T10:00:00+05:30');
  ctx.generateCyclesForAllTasks();
  const t2Dec08 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Due_Date === '2026-12-08' && c.Is_Demo === 'TRUE');
  assert.ok(t2Dec08);
  const earlyRes = ctx.withScriptLock(() => ctx.submitTicketCompletionInternal_(t2Dec08.Cycle_ID, 'TKT-FIXED-EARLY', 'employee.b@example.com', ss));
  assert.equal(earlyRes.status, 'COMPLETED');
  const t2Dec15 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-002' && c.Due_Date === '2026-12-15' && c.Is_Demo === 'TRUE');
  assert.ok(t2Dec15);
  assert.equal(ctx.classifyCycleForDashboard(t2Dec15, new Date('2026-12-05T10:00:00+05:30')), 'UPCOMING');
});

test('Regression: COMPLETION_BASED conditional upcoming message & 4-section Employee/Manager dashboards', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // Set TASK-003 (15-day) to COMPLETION_BASED
  const task3 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-003');
  task3.Recurrence_Mode = 'COMPLETION_BASED';
  ctx.writeSheetRowByIndex(tmSheet, ctx.HEADERS.TASK_MASTER, task3._rowIndex, task3);

  ctx.generateCyclesForAllTasks();

  // Advance past 2026-12-01 17:00 so TASK-003 is OVERDUE — must NOT generate a next cycle while overdue!
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-02T10:00:00+05:30');
  ctx.runSLAMonitor(ss);
  ctx.generateCyclesForAllTasks();
  const t3Cycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Task_ID === 'TASK-003' && c.Is_Demo === 'TRUE');
  assert.equal(t3Cycles.length, 1);
  assert.equal(t3Cycles[0].Status, 'OVERDUE');

  // Refresh both dashboards and verify 4 distinct sections + AWAITING COMPLETION conditional message
  ctx.refreshEmployeeDashboard(ss);
  ctx.refreshManagerDashboard(ss);

  const empValues = ss.getSheetByName('Employee_Dashboard').getDataRange().getValues().map((r) => r.join(' | '));
  assert.ok(empValues.some((row) => row.includes('1. Overdue Tasks (Action Required)')));
  assert.ok(empValues.some((row) => row.includes('2. Pending / Active Tasks (Within Action Window)')));
  assert.ok(empValues.some((row) => row.includes('3. Upcoming Scheduled Cycles (Before Action Window')));
  assert.ok(empValues.some((row) => row.includes('4. Completed & Submitted Tasks (Read-Only)')));
  assert.ok(empValues.some((row) => row.includes('(After Completion)') && row.includes('AWAITING COMPLETION') && row.includes('15 day(s)')));

  const mgrValues = ss.getSheetByName('Manager_Dashboard').getDataRange().getValues().map((r) => r.join(' | '));
  assert.ok(mgrValues.some((row) => row.includes('1. Overdue, Escalated & Evidence Review Queue')));
  assert.ok(mgrValues.some((row) => row.includes('2. Pending / Active Tasks (Within Action Window)')));
  assert.ok(mgrValues.some((row) => row.includes('3. Upcoming Scheduled Cycles (Before Action Window)')));
  assert.ok(mgrValues.some((row) => row.includes('4. Completed & Submitted Tasks')));
  assert.ok(mgrValues.some((row) => row.includes('(After Completion)') && row.includes('AWAITING COMPLETION') && row.includes('15 day(s)')));
});

test('Regression: Simulated 2026-12-20 action windows (7-day Dec 15->22, 15-day Dec 16->31, 30-day Dec 1->31), shorter override, and existing-cycle backfill', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // Initial generation on 2026-12-01, then advance simulated date to 2026-12-20 (Sunday)
  ctx.generateCyclesForAllTasks();
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-20T10:00:00+05:30');
  ctx.generateCyclesForAllTasks();

  const cycles = ctx.readSheetObjects(tcSheet).filter((c) => c.Is_Demo === 'TRUE');
  const prevMap = ctx.buildPrevCycleMap(cycles);
  const nowDec20 = new Date('2026-12-20T10:00:00+05:30');

  // 7-day task due 2026-12-22 -> Available_From = 2026-12-15 -> PENDING on 2026-12-20
  const c7 = cycles.find((c) => c.Task_ID === 'TASK-002' && c.Due_Date === '2026-12-22');
  assert.ok(c7);
  assert.equal(c7.Available_From, '2026-12-15');
  assert.equal(ctx.classifyCycleForDashboard(c7, nowDec20, prevMap[c7.Cycle_ID]), 'PENDING');

  // 15-day task due 2026-12-31 -> Available_From = 2026-12-16 -> PENDING on 2026-12-20
  const c15 = cycles.find((c) => c.Task_ID === 'TASK-003' && c.Due_Date === '2026-12-31');
  assert.ok(c15);
  assert.equal(c15.Available_From, '2026-12-16');
  assert.equal(ctx.classifyCycleForDashboard(c15, nowDec20, prevMap[c15.Cycle_ID]), 'PENDING');

  // 30-day task due 2026-12-31 -> Available_From = 2026-12-01 -> PENDING on 2026-12-20
  const c30 = cycles.find((c) => c.Task_ID === 'TASK-004' && c.Due_Date === '2026-12-31');
  assert.ok(c30);
  assert.equal(c30.Available_From, '2026-12-01');
  assert.equal(ctx.classifyCycleForDashboard(c30, nowDec20, prevMap[c30.Cycle_ID]), 'PENDING');

  // Daily working-day task: 2026-12-21 (Monday) has Available_From = 2026-12-21 -> UPCOMING on Sunday 2026-12-20
  const c1 = cycles.find((c) => c.Task_ID === 'TASK-001' && c.Due_Date === '2026-12-21');
  assert.ok(c1);
  assert.equal(c1.Available_From, '2026-12-21');
  assert.equal(ctx.classifyCycleForDashboard(c1, nowDec20, prevMap[c1.Cycle_ID]), 'UPCOMING');
  assert.equal(ctx.classifyCycleForDashboard(c1, new Date('2026-12-21T09:00:00+05:30'), prevMap[c1.Cycle_ID]), 'DUE_TODAY');

  // Precise timestamp boundary between adjacent 7-day cycles (2026-12-15 due at 17:00 vs 2026-12-22):
  assert.equal(ctx.classifyCycleForDashboard(c7, new Date('2026-12-15T16:59:59+05:30'), prevMap[c7.Cycle_ID]), 'UPCOMING');
  assert.equal(ctx.classifyCycleForDashboard(c7, new Date('2026-12-15T17:00:00+05:30'), prevMap[c7.Cycle_ID]), 'UPCOMING');
  assert.equal(ctx.classifyCycleForDashboard(c7, new Date('2026-12-15T17:00:01+05:30'), prevMap[c7.Cycle_ID]), 'PENDING');

  // Dashboards show Pending / Active Tasks populated at 2026-12-20 (not empty!)
  ctx.refreshEmployeeDashboard(ss);
  ctx.refreshManagerDashboard(ss);
  const empDashText = ss.getSheetByName('Employee_Dashboard').getDataRange().getValues().map((r) => r.join(' | '));
  assert.ok(empDashText.some((row) => row.includes(c7.Cycle_ID)));
  assert.ok(empDashText.some((row) => row.includes(c15.Cycle_ID)));
  assert.ok(empDashText.some((row) => row.includes(c30.Cycle_ID)));

  // Simulate legacy/stale cycles where Available_From was blank or equal to Due_Date, plus a COMPLETED/OVERDUE record
  c7.Available_From = '';
  c15.Available_From = c15.Due_Date;
  ctx.writeSheetRowByIndex(tcSheet, ctx.HEADERS.TASK_CYCLES, c7._rowIndex, c7);
  ctx.writeSheetRowByIndex(tcSheet, ctx.HEADERS.TASK_CYCLES, c15._rowIndex, c15);

  const overdueDaily = cycles.find((c) => c.Task_ID === 'TASK-001' && c.Due_Date === '2026-12-01');
  overdueDaily.Status = 'OVERDUE';
  overdueDaily.Available_From = '';
  ctx.writeSheetRowByIndex(tcSheet, ctx.HEADERS.TASK_CYCLES, overdueDaily._rowIndex, overdueDaily);

  // Running syncAvailableFromForEligibleCycles_ (or generateCyclesForAllTasks / setupSystem) safely backfills c7 & c15
  // without altering overdueDaily!
  ctx.generateCyclesForAllTasks();
  const afterSync = ctx.readSheetObjects(tcSheet).filter((c) => c.Is_Demo === 'TRUE');
  assert.equal(afterSync.find((c) => c.Cycle_ID === c7.Cycle_ID).Available_From, '2026-12-15');
  assert.equal(afterSync.find((c) => c.Cycle_ID === c15.Cycle_ID).Available_From, '2026-12-16');
  assert.equal(afterSync.find((c) => c.Cycle_ID === overdueDaily.Cycle_ID).Available_From, '');

  // Explicitly configured shorter Action_Window_Days = 3 on TASK-002 overrides default 7 -> 2026-12-19 for Dec 22 cycle
  const task2 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-002');
  task2.Action_Window_Days = '3';
  ctx.writeSheetRowByIndex(tmSheet, ctx.HEADERS.TASK_MASTER, task2._rowIndex, task2);
  ctx.withScriptLock(() => ctx.syncAvailableFromForEligibleCycles_(ss, 'TASK-002'));
  const c7Short = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === c7.Cycle_ID);
  assert.equal(c7Short.Available_From, '2026-12-19');
});

test('Regression: Concurrent-user filter isolation (Employee_Dashboard!B2 manager-only, UserProperties) & Employee Action Sidebar overdue/pending/rejected/submitted/upcoming visibility', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const empSheet = ss.getSheetByName('Employee_Dashboard');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // Generate on Dec 01, then advance to Dec 02 10:00 so Dec 01 cycles are OVERDUE (even before SLA monitor!)
  // and Dec 02 daily cycle is PENDING (DUE_TODAY), Dec 08 7-day is PENDING (within window), Dec 09 daily is UPCOMING.
  ctx.generateCyclesForAllTasks();
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-02T10:00:00+05:30');
  ctx.generateCyclesForAllTasks();

  // 1. Shared Employee_Dashboard!B2 is manager-only: Employee C editing B2 is reverted and does not affect Manager
  assert.equal(empSheet.getRange('B2').getValue(), 'ALL');
  setActiveUser('employee.c@example.com');
  empSheet.getRange('B2').setValue('Employee C');
  ctx.handleSheetEdit({ range: empSheet.getRange('B2'), oldValue: 'ALL', value: 'Employee C' });
  assert.equal(empSheet.getRange('B2').getValue(), 'ALL');

  // Manager CAN change shared Employee_Dashboard!B2
  setActiveUser('manager@allo.test');
  empSheet.getRange('B2').setValue('Employee C');
  ctx.handleSheetEdit({ range: empSheet.getRange('B2'), oldValue: 'ALL', value: 'Employee C' });
  assert.equal(empSheet.getRange('B2').getValue(), 'Employee C');

  // Manager's personal sidebar filter (UserProperties) is independent of Employee_Dashboard!B2 & Employee C's sidebar
  const mgrSideB = ctx.getEmployeeSidebarData('Employee B');
  assert.equal(mgrSideB.selectedFilter, 'Employee B');
  assert.equal(empSheet.getRange('B2').getValue(), 'Employee C'); // Shared B2 untouched by sidebar filter

  // Employee C's sidebar ignores any passed filter and returns ONLY Employee C's tasks
  setActiveUser('employee.c@example.com');
  const empCSide = ctx.getEmployeeSidebarData('Employee B');
  assert.equal(empCSide.role, 'EMPLOYEE');
  assert.ok(empCSide.cycles.length >= 1);
  assert.ok(empCSide.cycles.every((c) => c.assignedTo === 'Employee C'));
  // Employee C sees their Dec 01 OVERDUE task with OVERDUE badge & TICKET_ID_AND_EVIDENCE
  const empCOverdue = empCSide.cycles.find((c) => c.dueDate === '2026-12-01');
  assert.ok(empCOverdue);
  assert.equal(empCOverdue.status, 'OVERDUE');
  assert.equal(empCOverdue.proofType, 'TICKET_ID_AND_EVIDENCE');
  assert.ok(empCOverdue.verificationCode);

  // Manager's saved sidebar filter remains 'Employee B' (independent of Employee C!)
  setActiveUser('manager@allo.test');
  const mgrSideReopen = ctx.getEmployeeSidebarData('');
  assert.equal(mgrSideReopen.selectedFilter, 'Employee B');

  // 2. Employee A: test OVERDUE + PENDING + EVIDENCE_REJECTED + EVIDENCE_SUBMITTED + UPCOMING + unauthorized exclusion
  // Submit & reject Dec 01 daily task for Employee A, and submit Dec 02 daily task so it is EVIDENCE_SUBMITTED
  setActiveUser('employee.a@example.com');
  const empAInit = ctx.getEmployeeSidebarData('');
  const aDec01 = empAInit.cycles.find((c) => c.dueDate === '2026-12-01');
  const aDec02 = empAInit.cycles.find((c) => c.dueDate === '2026-12-02');
  assert.ok(aDec01 && aDec02);
  assert.equal(aDec01.status, 'OVERDUE');
  assert.equal(aDec01.proofType, 'EVIDENCE_REQUIRED');
  assert.equal(aDec02.status, 'PENDING');
  assert.equal(aDec02.proofType, 'SELF_CONFIRMATION');

  // Employee A submits Dec 01 overdue evidence -> Manager rejects with reason
  ctx.submitEvidenceCompletion({
    cycleId: aDec01.cycleId,
    fileName: 'bad.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('bad').toString('base64')
  });
  setActiveUser('manager@allo.test');
  ctx.reviewEvidence(aDec01.cycleId, 'REJECT', 'Verification code blurred');

  // Set Dec 02 daily task to EVIDENCE_SUBMITTED via direct status update for awaitingReview check
  const aDec02Row = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === aDec02.cycleId);
  aDec02Row.Status = 'EVIDENCE_SUBMITTED';
  aDec02Row.Evidence_Review_Status = 'PENDING';
  ctx.writeSheetRowByIndex(tcSheet, ctx.HEADERS.TASK_CYCLES, aDec02Row._rowIndex, aDec02Row);

  setActiveUser('employee.a@example.com');
  const empAView = ctx.getEmployeeSidebarData('Employee C');
  // Strictly Employee A only (Employee B & C excluded)
  assert.ok(empAView.cycles.every((c) => c.assignedTo === 'Employee A'));
  assert.ok(empAView.awaitingReview.every((c) => c.assignedTo === 'Employee A'));
  assert.ok(empAView.upcomingCycles.every((c) => c.assignedTo === 'Employee A'));

  // Rejected cycle is in actionable cycles with rejection note & verification code
  const rejectedCard = empAView.cycles.find((c) => c.cycleId === aDec01.cycleId);
  assert.ok(rejectedCard);
  assert.equal(rejectedCard.status, 'EVIDENCE_REJECTED');
  assert.equal(rejectedCard.reviewNotes, 'Verification code blurred');
  assert.ok(rejectedCard.verificationCode);

  // EVIDENCE_SUBMITTED is in awaitingReview, NOT in actionable cycles (no duplicate submission)
  assert.ok(empAView.awaitingReview.some((c) => c.cycleId === aDec02.cycleId));
  assert.ok(!empAView.cycles.some((c) => c.cycleId === aDec02.cycleId));

  // UPCOMING (2026-12-03) is in upcomingCycles, NOT in actionable cycles
  assert.ok(empAView.upcomingCycles.some((c) => c.dueDate === '2026-12-03'));
  assert.ok(!empAView.cycles.some((c) => c.dueDate === '2026-12-03'));

  // Shared Employee_Dashboard!B2 ('Employee C') was never altered by Employee A's sidebar usage
  assert.equal(empSheet.getRange('B2').getValue(), 'Employee C');
});

test('Regression (P0 Security): Employee cannot self-promote via MANAGER_EMAIL single edit or multi-cell paste; invalid cycle email & unauthorized admin calls rejected', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const cfgSheet = ss.getSheetByName('Configuration');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // Find MANAGER_EMAIL row
  const cfgVals = cfgSheet.getDataRange().getValues();
  const mgrRowIdx = cfgVals.findIndex((r) => String(r[0]).trim() === 'MANAGER_EMAIL') + 1;
  assert.ok(mgrRowIdx >= 2);

  // 1. Employee B attempts single-cell edit of MANAGER_EMAIL to their own email -> REJECTED & REVERTED
  setActiveUser('employee.b@example.com');
  cfgSheet.getRange(mgrRowIdx, 2).setValue('employee.b@example.com');
  ctx.handleSheetEdit({
    range: cfgSheet.getRange(mgrRowIdx, 2),
    oldValue: 'manager@allo.test',
    value: 'employee.b@example.com'
  });
  assert.equal(ctx.loadConfig(ss).MANAGER_EMAIL, 'manager@allo.test');

  // 2. Employee B attempts multi-cell paste (oldValue undefined) over Configuration col 2 -> REVERTED & trusted auth preserved
  cfgSheet.getRange(mgrRowIdx, 2, 2, 1).setValues([['employee.b@example.com'], ['employee.b@example.com']]);
  ctx.handleSheetEdit({ range: cfgSheet.getRange(mgrRowIdx, 2, 2, 1) });
  assert.equal(ctx.loadConfig(ss).MANAGER_EMAIL, 'manager@allo.test');

  // 3. Employee B cannot call public admin functions directly
  assert.throws(() => ctx.setDailyCompletionMethod('EVIDENCE_REQUIRED', ss), /Unauthorized/);
  assert.throws(() => ctx.resetDemoData(ss), /Unauthorized/);
  assert.throws(() => ctx.runLiveTestBatch('BATCH_1', ss), /Unauthorized/);

  // 4. Cycle with missing/invalid Employee_Email cannot be completed by any employee
  setActiveUser('manager@allo.test');
  ctx.generateCyclesForAllTasks();
  const c1 = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');
  c1.Employee_Email = '';
  ctx.writeSheetRowByIndex(tcSheet, ctx.HEADERS.TASK_CYCLES, c1._rowIndex, c1);
  setActiveUser('employee.a@example.com');
  assert.throws(() => ctx.submitDailySelfConfirmation(c1.Cycle_ID), /missing or invalid assigned Employee_Email/);
});

test('Regression (P0 SLA): No duplicate email when appendNotificationLog fails after MailApp.sendEmail succeeds', () => {
  const env = setupLiveWithTime('2026-12-01T17:15:00+05:30', 'manager@allo.test');
  const { ctx, ss, sentEmails } = env;
  ctx.setConfigValue(ss, 'DRY_RUN_MODE', 'FALSE');
  ctx.generateCyclesForAllTasks();
  const c1 = ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).find((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');

  // Inject failure in appendNotificationLog on first call AFTER MailApp.sendEmail succeeds
  const origAppend = ctx.appendNotificationLog;
  let appendCalls = 0;
  ctx.appendNotificationLog = function () {
    appendCalls++;
    if (appendCalls === 1) {
      throw new Error('Simulated Notification_Log write failure');
    }
    return origAppend.apply(this, arguments);
  };

  const res = ctx.sendEmailWithRetry_(ss, 'MANAGER_ALERT', c1, ['manager@allo.test'], 'Alert Subject', 'Body', ctx.loadConfig(ss));
  assert.equal(res.ok, true);
  assert.equal(res.status, 'SENT');
  assert.equal(sentEmails.length, 1); // Sent EXACTLY ONCE despite appendNotificationLog throwing!

  // Restore appendNotificationLog and run SLA monitor: pending log is recovered without resending email for c1
  ctx.appendNotificationLog = origAppend;
  ctx.runSLAMonitorInternal_(ss, { taskIdFilter: 'TASK-001' });
  assert.equal(sentEmails.length, 1); // Still 1 email!
  const logs = ctx.readSheetObjects(ss.getSheetByName('Notification_Log')).filter((l) => l.Cycle_ID === c1.Cycle_ID && l.Event_Type === 'MANAGER_ALERT');
  assert.equal(logs.length, 1);
  assert.equal(logs[0].Status, 'SENT');
});

test('Regression (P0 SLA): Unresolved EVIDENCE_SUBMITTED task exceeding resolution SLA triggers Leadership Escalation', () => {
  const env = setupLiveWithTime('2026-12-01T17:15:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  ctx.generateCyclesForAllTasks();

  const tcSheet = ss.getSheetByName('Task_Cycles');
  const dailyCycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-001' && c.Is_Demo === 'TRUE');

  // 1. Deadline missed -> OVERDUE + Manager Alert + Manager Ack
  ctx.runSLAMonitor(ss);
  ctx.acknowledgeOverdueCycle(dailyCycle.Cycle_ID, 'Acked', 'Waiting for screenshot');

  // 2. Employee A submits evidence -> Status = EVIDENCE_SUBMITTED
  setActiveUser('employee.a@example.com');
  ctx.submitEvidenceCompletion({
    cycleId: dailyCycle.Cycle_ID,
    fileName: 'proof.png',
    mimeType: 'image/png',
    base64Data: Buffer.from('proof').toString('base64')
  });
  const afterSubmit = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === dailyCycle.Cycle_ID);
  assert.equal(afterSubmit.Status, 'EVIDENCE_SUBMITTED');

  // 3. Resolution SLA expires (2026-12-02 11:05 AM IST) without manager approval -> Leadership Escalation sent!
  setActiveUser('manager@allo.test');
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-02T11:05:00+05:30');
  ctx.runSLAMonitor(ss);

  const escLogs = ctx.readSheetObjects(ss.getSheetByName('Notification_Log')).filter(
    (l) => l.Cycle_ID === dailyCycle.Cycle_ID && l.Event_Type === 'LEADERSHIP_ESCALATION'
  );
  assert.equal(escLogs.length, 1);
});

test('Regression (P1 Formatting): Dynamic section growth & shrinkage leaves zero stale dark-blue headers or white-on-light text', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  ctx.generateCyclesForAllTasks();

  // First refresh at 10:00: 0 overdue, 4 pending
  ctx.refreshEmployeeDashboard(ss);
  ctx.refreshManagerDashboard(ss);

  // Advance to 17:15 with REQUIRE_EVIDENCE_ON_OVERDUE=FALSE -> 4 overdue, 0 pending (sections shift up/down!)
  ctx.setConfigValue(ss, 'REQUIRE_EVIDENCE_ON_OVERDUE', 'FALSE');
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-01T17:15:00+05:30');
  ctx.runSLAMonitor(ss);

  // Now complete all 4 overdue tasks -> Overdue section shrinks back to 1 placeholder row!
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const allDemo = ctx.readSheetObjects(tcSheet).filter((c) => c.Is_Demo === 'TRUE' && c.Status === 'OVERDUE');
  allDemo.forEach((c) => {
    setActiveUser(c.Employee_Email);
    if (c.Proof_Type === 'SELF_CONFIRMATION') {
      ctx.submitDailySelfConfirmation(c.Cycle_ID);
    } else if (c.Proof_Type === 'TICKET_ID') {
      ctx.submitTicketCompletion(c.Cycle_ID, 'TKT-1234');
    } else {
      ctx.submitEvidenceCompletion({
        cycleId: c.Cycle_ID,
        fileName: 'p.png',
        mimeType: 'image/png',
        base64Data: Buffer.from('p').toString('base64')
      });
      setActiveUser('manager@allo.test');
      ctx.reviewEvidence(c.Cycle_ID, 'APPROVE', 'OK');
    }
  });

  setActiveUser('manager@allo.test');
  ctx.refreshEmployeeDashboard(ss);
  ctx.refreshManagerDashboard(ss);

  // Inspect EVERY populated cell on Employee_Dashboard and Manager_Dashboard:
  // If background is white/light (#FFFFFF), fontColor must NEVER be white (#FFFFFF)!
  [ss.getSheetByName('Employee_Dashboard'), ss.getSheetByName('Manager_Dashboard')].forEach((sh) => {
    const lastR = sh.getLastRow();
    const lastC = sh.getDataRange().getValues()[0].length;
    for (let r = 1; r <= lastR; r++) {
      for (let c = 1; c <= lastC; c++) {
        const rng = sh.getRange(r, c);
        const bg = String(rng.getBackground()).toUpperCase();
        const fg = String(rng.getFontColor()).toUpperCase();
        if (bg === '#FFFFFF' && fg === '#FFFFFF') {
          assert.fail(`Unreadable white-on-white cell at ${sh.getName()} R${r}C${c}`);
        }
      }
    }
  });
});

test('Regression (P1 Diagnostics): Matching Assigned_To name with different Employee_Email is excluded from sidebar and flagged by diagnoseAssignmentMismatches', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;
  const tmSheet = ss.getSheetByName('Task_Master');
  const tcSheet = ss.getSheetByName('Task_Cycles');

  // Add TASK-006 assigned to "Employee C" name, but with a different email!
  ctx.appendSheetObject(tmSheet, ctx.HEADERS.TASK_MASTER, {
    Task_ID: 'TASK-006',
    Task_Name: 'Mismatch Diagnostic Task',
    Assigned_To: 'Employee C',
    Employee_Email: 'other.person@example.com',
    Recurrence_Type: 'INTERVAL_DAYS',
    Recurrence_Days: '7',
    Recurrence_Mode: 'FIXED_SCHEDULE',
    Proof_Type: 'TICKET_ID',
    Ticket_Regex: '^TKT-[0-9]+$',
    Deadline_Time: '17:00',
    Active: 'TRUE',
    Notes: '',
    Created_At: '2026-12-01T09:00:00+05:30',
    Updated_At: '2026-12-01T09:00:00+05:30',
    Initial_Due_Date: '2026-12-01',
    Action_Window_Days: '7'
  });
  ctx.generateCyclesForAllTasks();

  // Employee C's personal sidebar MUST NOT expose TASK-006 even though Assigned_To === 'Employee C'
  setActiveUser('employee.c@example.com');
  const empCSide = ctx.getEmployeeSidebarData('');
  assert.ok(!empCSide.cycles.some((c) => c.taskName === 'Mismatch Diagnostic Task'));

  // Manager diagnostic detects NAME_MAPPED_TO_MULTIPLE_EMAILS
  setActiveUser('manager@allo.test');
  const diag = ctx.diagnoseAssignmentMismatches();
  assert.ok(diag.taskIssues.some((i) => i.issue === 'NAME_MAPPED_TO_MULTIPLE_EMAILS' && i.assignedTo === 'Employee C'));

  // Manager explicitly reassigns cycle ownership with audit trail -> now visible to Employee C
  const t6Cycle = ctx.readSheetObjects(tcSheet).find((c) => c.Task_ID === 'TASK-006' && c.Due_Date === '2026-12-01');
  ctx.reassignCycleOwnership(t6Cycle.Cycle_ID, 'Employee C', 'employee.c@example.com', 'Corrected email mismatch');
  setActiveUser('employee.c@example.com');
  const empCAfter = ctx.getEmployeeSidebarData('');
  assert.ok(empCAfter.cycles.some((c) => c.cycleId === t6Cycle.Cycle_ID));
});

test('Regression (P1 Isolation): DEMO_SIMULATED_NOW never alters LIVE cycle eligibility or timestamps', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss } = env;
  const tcSheet = ss.getSheetByName('Task_Cycles');
  const tmSheet = ss.getSheetByName('Task_Master');
  const task2 = ctx.readSheetObjects(tmSheet).find((t) => t.Task_ID === 'TASK-002');

  // Insert a LIVE cycle (Is_Demo = 'FALSE') due far in the future with blank Available_From
  const liveCycle = ctx.buildCycleObject(task2, '2026-12-22', ctx.loadConfig(ss), false);
  liveCycle.Available_From = '';
  liveCycle.Updated_At = '2026-12-01T10:00:00+05:30';
  ctx.appendSheetObject(tcSheet, ctx.HEADERS.TASK_CYCLES, liveCycle);

  // With DEMO_MODE=TRUE and DEMO_SIMULATED_NOW='2026-12-20T10:00:00+05:30', run demo cycle generation
  ctx.setConfigValue(ss, 'DEMO_SIMULATED_NOW', '2026-12-20T10:00:00+05:30');
  ctx.generateCyclesForAllTasksInternal_(ss, { isDemo: true });

  // LIVE cycle's Updated_At must NOT be stamped with 2026-12-20 (demo clock)!
  const liveAfter = ctx.readSheetObjects(tcSheet).find((c) => c.Cycle_ID === liveCycle.Cycle_ID);
  assert.equal(liveAfter.Updated_At, '2026-12-01T10:00:00+05:30');
  assert.equal(liveAfter.Available_From, '');
});

test('Regression (P1 LiveTestRunner): All 4 isolated batches pass independently against pre-existing demo state with zero leaked rows', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, sentEmails } = env;

  // Populate pre-existing demo state for TASK-001..004 first
  ctx.generateCyclesForAllTasks();
  const tmBefore = ctx.readSheetObjects(ss.getSheetByName('Task_Master')).length;
  const tcBefore = ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).length;

  ['BATCH_1', 'BATCH_2', 'BATCH_3', 'BATCH_4'].forEach((batchKey) => {
    const res = ctx.runLiveTestBatch(batchKey, ss);
    assert.equal(res.passed, true, `${batchKey} failed: ${res.error}`);
  });

  // Zero emails sent and zero leaked rows in Task_Master or Task_Cycles
  assert.equal(sentEmails.length, 0);
  assert.equal(ctx.readSheetObjects(ss.getSheetByName('Task_Master')).length, tmBefore);
  assert.equal(ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).length, tcBefore);
});

test('Evaluator Setup Wizard: Production protection, submission binding, email validation, DRY_RUN default, idempotency, and isolation', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser, triggers } = env;
  ctx.generateCyclesForAllTasks();

  const origFolderId = ctx.loadConfig(ss).EVIDENCE_FOLDER_ID;
  const origCyclesCount = ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).length;

  // 1. Production authorization remains unchanged: evaluator mode is disabled by default
  assert.equal(ctx.isEvaluatorModeActive_(ss), false);
  assert.equal(ctx.buildRoleMenuDescriptor('employee.a@example.com', ss).showEvaluatorWizard, false);
  assert.equal(ctx.buildRoleMenuDescriptor('manager@allo.test', ss).showEvaluatorWizard, false);
  setActiveUser('employee.a@example.com');
  assert.throws(() => ctx.initializeEvaluatorEnvironment({ managerEmail: 'employee.a@example.com' }, ss), /disabled on this spreadsheet/);

  // 2. Unauthorized users (employees / anonymous / outsiders) cannot enable evaluator mode in production
  assert.throws(() => ctx.enableSubmissionEvaluatorMode(ss), /Unauthorized/);
  setActiveUser('system/anonymous');
  assert.throws(() => ctx.enableSubmissionEvaluatorMode(ss), /User identity unavailable/);

  // 3. Manager designates the submission copy; unauthenticated users still cannot initialize
  setActiveUser('manager@allo.test');
  const enRes = ctx.enableSubmissionEvaluatorMode(ss);
  assert.equal(enRes.ok, true);
  assert.equal(enRes.dryRunMode, 'TRUE');
  assert.equal(ctx.isEvaluatorModeActive_(ss), true);

  setActiveUser('system/anonymous');
  assert.throws(() => ctx.getEvaluatorWizardData(ss), /Authentication required/);
  assert.throws(() => ctx.initializeEvaluatorEnvironment({ managerEmail: 'eval@example.com' }, ss), /Authentication required/);

  // 4. Authenticated evaluator (unknown prior to init) sees Wizard & configures Manager, multiple Leadership, and Employee emails
  setActiveUser('hiring.evaluator@company.com');
  assert.equal(ctx.buildRoleMenuDescriptor('hiring.evaluator@company.com', ss).showEvaluatorWizard, true);
  const wizData = ctx.getEvaluatorWizardData(ss);
  assert.equal(wizData.dryRunMode, true);

  // 5. Invalid email addresses are rejected
  assert.throws(() => ctx.initializeEvaluatorEnvironment({ managerEmail: 'not-an-email' }, ss), /Invalid Manager Email/);
  assert.throws(() => ctx.initializeEvaluatorEnvironment({
    managerEmail: 'hiring.evaluator@company.com',
    leadershipEmails: 'good@company.com, bad-email'
  }, ss), /Invalid Leadership Email/);
  assert.throws(() => ctx.initializeEvaluatorEnvironment({
    managerEmail: 'hiring.evaluator@company.com',
    employeeEmails: { 'Employee A': 'bad' }
  }, ss), /Invalid email for Employee A/);

  // 6. Successful initialization keeps DRY_RUN_MODE=TRUE by default, creates separate evidence folder, updates Task_Master & trusted auth
  const init1 = ctx.initializeEvaluatorEnvironment({
    managerEmail: 'hiring.evaluator@company.com',
    leadershipEmails: 'vp.ops@company.com, ceo@company.com',
    employeeEmails: {
      'Employee A': 'eval.emp.a@company.com',
      'Employee B': 'eval.emp.b@company.com',
      'Employee C': 'eval.emp.c@company.com'
    },
    installTriggers: true,
    enableRealEmails: true,
    confirmRealEmails: false // Missing explicit confirmation -> MUST stay DRY_RUN=TRUE!
  }, ss);
  assert.equal(init1.ok, true);
  assert.equal(init1.dryRunMode, 'TRUE');
  assert.equal(init1.triggersInstalled, true);
  assert.equal(init1.triggerOwner, 'hiring.evaluator@company.com');
  assert.equal(triggers.length, 2);
  assert.notEqual(init1.evidenceFolderId, origFolderId);

  const cfgAfter = ctx.loadConfig(ss);
  assert.equal(cfgAfter.MANAGER_EMAIL, 'hiring.evaluator@company.com');
  assert.equal(cfgAfter.LEADERSHIP_EMAILS, 'vp.ops@company.com, ceo@company.com');
  assert.equal(cfgAfter.DRY_RUN_MODE, 'TRUE');
  assert.equal(ctx.getTrustedAuthConfig_(ss).MANAGER_EMAIL, 'hiring.evaluator@company.com');
  assert.equal(ctx.buildRoleMenuDescriptor('hiring.evaluator@company.com', ss).showManagerSidebar, true);

  // Explicit confirmation + valid emails can disable DRY_RUN_MODE when evaluator intentionally chooses
  const initReal = ctx.initializeEvaluatorEnvironment({
    managerEmail: 'hiring.evaluator@company.com',
    leadershipEmails: 'vp.ops@company.com, ceo@company.com',
    employeeEmails: {
      'Employee A': 'eval.emp.a@company.com',
      'Employee B': 'eval.emp.b@company.com',
      'Employee C': 'eval.emp.c@company.com'
    },
    installTriggers: true,
    enableRealEmails: true,
    confirmRealEmails: true
  }, ss);
  assert.equal(initReal.dryRunMode, 'FALSE');

  // 7. Repeated initialization is idempotent: zero duplicate triggers & existing Task_Cycles preserved
  assert.equal(triggers.length, 2);
  assert.equal(ctx.readSheetObjects(ss.getSheetByName('Task_Cycles')).length, origCyclesCount);
  const audits = ctx.readSheetObjects(ss.getSheetByName('Audit_Log'));
  assert.ok(audits.some((a) => a.Action === 'EVALUATOR_SETUP_COMPLETED' && a.Actor === 'hiring.evaluator@company.com'));

  // 8. Isolation: different spreadsheet ID rejects evaluator mode (prevents copy/original cross-contamination)
  ss.setId('different-original-spreadsheet-id');
  assert.equal(ctx.isEvaluatorModeActive_(ss), false);
  assert.throws(() => ctx.initializeEvaluatorEnvironment({ managerEmail: 'hiring.evaluator@company.com' }, ss), /disabled on this spreadsheet/);
});

test('Evaluator Setup Wizard: Blank onOpen identity menu visibility, production/mismatched-ID hiding, and explicit-invocation auth', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser } = env;

  // 1. Production mode with blank identity: wizard menu hidden
  const prodBlankDesc = ctx.buildRoleMenuDescriptor('', ss);
  assert.equal(prodBlankDesc.showEvaluatorWizard, false);
  assert.equal(prodBlankDesc.showManagerSidebar, false);
  assert.equal(prodBlankDesc.showAdminMenu, false);

  // Enable evaluator mode on designated submission copy
  ctx.enableSubmissionEvaluatorMode(ss);

  // 2. Evaluator mode enabled with blank onOpen user identity: wizard menu visible, manager/admin menus still hidden
  const evalBlankDesc = ctx.buildRoleMenuDescriptor('', ss);
  assert.equal(evalBlankDesc.showEvaluatorWizard, true);
  assert.equal(evalBlankDesc.showManagerSidebar, false);
  assert.equal(evalBlankDesc.showAdminMenu, false);

  // 3. Mismatched spreadsheet ID: wizard menu hidden even when evaluator mode was enabled for another ID
  const origId = ss.getId();
  ss.setId('mismatched-spreadsheet-id');
  const mismatchDesc = ctx.buildRoleMenuDescriptor('', ss);
  assert.equal(mismatchDesc.showEvaluatorWizard, false);
  ss.setId(origId);

  // 4. Unauthenticated explicit invocation / initialization: rejected with troubleshooting message
  setActiveUser('system/anonymous');
  assert.throws(() => ctx.getEvaluatorWizardData(ss), /Authentication required: Google Apps Script could not identify your Google account email/);
  assert.throws(() => ctx.initializeEvaluatorEnvironment({ managerEmail: 'eval2@gmail.com' }, ss), /Authentication required/);

  // 5. Authenticated evaluator initialization: allowed
  setActiveUser('eval2@gmail.com');
  const initRes = ctx.initializeEvaluatorEnvironment({ managerEmail: 'eval2@gmail.com' }, ss);
  assert.equal(initRes.ok, true);
  assert.equal(initRes.managerEmail, 'eval2@gmail.com');
  assert.equal(initRes.dryRunMode, 'TRUE');
});

test('Evaluator Setup Wizard: Actual onOpen() adds Open Evaluator Setup Wizard for UNAUTHORIZED external Editor (including AuthMode.LIMITED)', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser, createdMenus } = env;

  // Enable evaluator mode on submission copy
  ctx.enableSubmissionEvaluatorMode(ss);

  // 1. Unauthorized external Editor with authenticated email (e.g. sunny5ranjan@gmail.com -> Role: UNAUTHORIZED)
  setActiveUser('external.editor@gmail.com');
  assert.equal(ctx.getUserRoleContext('external.editor@gmail.com', ss).role, 'UNAUTHORIZED');
  ctx.onOpen();
  assert.equal(createdMenus.length, 1);
  const menuItems1 = createdMenus[0].items.filter((i) => !i.separator).map((i) => i.label);
  assert.ok(menuItems1.includes('Open Employee Action Sidebar'));
  assert.ok(menuItems1.includes('Check My Access'));
  assert.ok(menuItems1.includes('Open Evaluator Setup Wizard'));

  // 2. Simulate AuthMode.LIMITED in simple onOpen() where PropertiesService.getScriptProperties() throws & identity is blank
  setActiveUser('system/anonymous');
  const origGetScriptProps = ctx.PropertiesService.getScriptProperties;
  ctx.PropertiesService.getScriptProperties = () => {
    throw new Error('AuthMode.LIMITED: ScriptProperties unavailable');
  };
  ctx.onOpen();
  assert.equal(createdMenus.length, 2);
  const menuItems2 = createdMenus[1].items.filter((i) => !i.separator).map((i) => i.label);
  assert.ok(menuItems2.includes('Open Evaluator Setup Wizard'));

  // Restore ScriptProperties and verify server-side check still blocks unauthenticated wizard open/submit
  ctx.PropertiesService.getScriptProperties = origGetScriptProps;
  assert.throws(() => ctx.getEvaluatorWizardData(ss), /Authentication required/);
});

test('Evaluator Setup Wizard: Immediate Manager menu rebuild after init, Refresh My Access visibility, and Check My Access menu upgrade', () => {
  const env = setupLiveWithTime('2026-12-01T10:00:00+05:30', 'manager@allo.test');
  const { ctx, ss, setActiveUser, createdMenus, alerts } = env;

  ctx.enableSubmissionEvaluatorMode(ss);

  // 1. External evaluator initializes their own email as Manager -> menu immediately rebuilds with full Manager submenus
  setActiveUser('ext.evaluator@gmail.com');
  const res = ctx.initializeEvaluatorEnvironment({ managerEmail: 'ext.evaluator@gmail.com' }, ss);
  assert.equal(res.ok, true);
  assert.equal(ctx.getTrustedAuthConfig_(ss).MANAGER_EMAIL, 'ext.evaluator@gmail.com');
  assert.equal(createdMenus.length, 1);
  const initMenu = createdMenus[0];
  assert.ok(initMenu.items.some((i) => i.label === 'Open Manager Review Sidebar'));
  assert.ok(initMenu.items.some((i) => i.label === 'Refresh My Access'));
  assert.ok(initMenu.items.some((i) => i.label === 'Open Evaluator Setup Wizard'));
  assert.ok(initMenu.subMenus.some((s) => s.title === 'Demo & Testing'));
  assert.ok(initMenu.subMenus.some((s) => s.title === 'Admin & Setup'));

  // 2. Simulate browser reload where simple onOpen() runs with blank identity -> Refresh My Access & Wizard still visible
  setActiveUser('system/anonymous');
  ctx.onOpen();
  assert.equal(createdMenus.length, 2);
  const reloadMenu = createdMenus[1];
  assert.ok(!reloadMenu.items.some((i) => i.label === 'Open Manager Review Sidebar'));
  assert.ok(reloadMenu.items.some((i) => i.label === 'Check My Access'));
  assert.ok(reloadMenu.items.some((i) => i.label === 'Refresh My Access'));
  assert.ok(reloadMenu.items.some((i) => i.label === 'Open Evaluator Setup Wizard'));

  // 3. Clicking Check My Access / Refresh My Access runs in authenticated context and restores full Manager menu
  setActiveUser('ext.evaluator@gmail.com');
  ctx.menuCheckMyAccess();
  assert.equal(createdMenus.length, 3);
  const refreshedMenu = createdMenus[2];
  assert.ok(refreshedMenu.items.some((i) => i.label === 'Open Manager Review Sidebar'));
  assert.ok(refreshedMenu.subMenus.some((s) => s.title === 'Admin & Setup'));
  assert.ok(alerts[0].includes('ext.evaluator@gmail.com'));
});
