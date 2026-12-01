const test = require('node:test');
const assert = require('node:assert/strict');
const { createGasContext } = require('./gasMock');

test('IST date/time parsing and formatting are timezone-independent', () => {
  const { ctx } = createGasContext();
  const dt = ctx.parseDateTimeIST('2026-12-01', '17:00');
  assert.equal(ctx.formatDateIST(dt), '2026-12-01');
  assert.equal(ctx.formatTimestampIST(dt), '2026-12-01T17:00:00+05:30');
});

test('Working days and holidays skip weekends and configured holidays', () => {
  const { ctx } = createGasContext();
  const cfg = {
    WORKING_DAYS: 'MON,TUE,WED,THU,FRI',
    HOLIDAYS: '2026-12-07' // Monday holiday
  };
  // 2026-12-04 is Friday -> next working day skips Sat(05), Sun(06), and Mon(07 holiday) -> Tue(08)
  assert.equal(ctx.isWorkingDay('2026-12-04', cfg), true);
  assert.equal(ctx.isWorkingDay('2026-12-05', cfg), false);
  assert.equal(ctx.isWorkingDay('2026-12-07', cfg), false);
  assert.equal(ctx.getNextWorkingDay('2026-12-04', cfg), '2026-12-08');
});

test('Recurrence calculation handles WORKING_DAILY, 7, 15, 30, and custom intervals', () => {
  const { ctx } = createGasContext();
  const cfg = { WORKING_DAYS: 'MON,TUE,WED,THU,FRI', HOLIDAYS: '' };

  const dailyTask = { Recurrence_Type: 'WORKING_DAILY', Recurrence_Days: '1' };
  assert.equal(ctx.calculateNextDueDate(dailyTask, '2026-12-04', cfg), '2026-12-07'); // Fri -> Mon

  const task7 = { Recurrence_Type: 'INTERVAL_DAYS', Recurrence_Days: '7' };
  assert.equal(ctx.calculateNextDueDate(task7, '2026-12-01', cfg), '2026-12-08');

  const task15 = { Recurrence_Type: 'INTERVAL_DAYS', Recurrence_Days: '15' };
  // 2026-12-04 + 15 = 2026-12-19 (Sat) -> shifts to Mon 2026-12-21
  assert.equal(ctx.calculateNextDueDate(task15, '2026-12-04', cfg), '2026-12-21');

  const task30 = { Recurrence_Type: 'INTERVAL_DAYS', Recurrence_Days: '30' };
  // 2026-12-01 + 30 = 2026-12-31 (Thu)
  assert.equal(ctx.calculateNextDueDate(task30, '2026-12-01', cfg), '2026-12-31');

  const customTask = { Recurrence_Type: 'INTERVAL_DAYS', Recurrence_Days: '10' };
  assert.equal(ctx.calculateNextDueDate(customTask, '2026-12-01', cfg), '2026-12-11');
});

test('Deterministic Cycle ID and Verification Code generation', () => {
  const { ctx } = createGasContext();
  const id1 = ctx.generateDeterministicCycleId('TASK-001', '2026-12-01', false);
  const id2 = ctx.generateDeterministicCycleId('TASK-001', '2026-12-01', false);
  const demoId = ctx.generateDeterministicCycleId('TASK-001', '2026-12-01', true);

  assert.equal(id1, 'TASK-001-2026-12-01');
  assert.equal(id1, id2);
  assert.equal(demoId, 'DEMO-TASK-001-2026-12-01');

  const code1 = ctx.generateVerificationCode(id1);
  const code2 = ctx.generateVerificationCode(id1);
  assert.match(code1, /^AO-[A-Z0-9]{6}$/);
  assert.equal(code1, code2);
});

test('Resolution deadline is 11:00 AM IST on next configured working day', () => {
  const { ctx } = createGasContext();
  const cfg = {
    WORKING_DAYS: 'MON,TUE,WED,THU,FRI',
    HOLIDAYS: '',
    RESOLUTION_DEADLINE_TIME: '11:00'
  };
  // Friday 2026-12-04 -> Monday 2026-12-07 11:00 IST
  const resDt = ctx.getResolutionDeadlineDate('2026-12-04', cfg);
  assert.equal(ctx.formatTimestampIST(resDt), '2026-12-07T11:00:00+05:30');
});

test('normalizeTimeString and normalizeDateString handle Google Sheets Date-coerced 17:00 IST values', () => {
  const { ctx } = createGasContext();
  // Simulate Google Sheets converting "17:00" into a Date object in UTC (11:30 UTC = 17:00 IST)
  const sheetsTimeDate = new Date(Date.UTC(1899, 11, 30, 11, 30, 0));
  assert.equal(ctx.normalizeTimeString(sheetsTimeDate, '17:00'), '17:00');
  assert.equal(ctx.normalizeTimeString('5:00 PM', '17:00'), '17:00');
  assert.equal(ctx.normalizeTimeString('17:00:00', '17:00'), '17:00');

  const dueDt = ctx.parseDateTimeIST('2026-12-01', sheetsTimeDate);
  assert.equal(ctx.formatTimestampIST(dueDt), '2026-12-01T17:00:00+05:30');

  const sheetsDueDate = new Date(Date.UTC(2026, 11, 1, 0, 0, 0));
  assert.equal(ctx.normalizeDateString(sheetsDueDate), '2026-12-01');
});

test('classifyCycleForDashboard distinguishes COMPLETED, EVIDENCE_PENDING, OVERDUE, DUE_TODAY, and UPCOMING', () => {
  const { ctx } = createGasContext();
  const today = '2026-12-01';
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'COMPLETED', Due_Date: '2026-12-01' }, today), 'COMPLETED');
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'EVIDENCE_VERIFIED', Due_Date: '2026-12-01' }, today), 'COMPLETED');
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'EVIDENCE_SUBMITTED', Due_Date: '2026-12-01' }, today), 'EVIDENCE_PENDING');
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'OVERDUE', Due_Date: '2026-11-30' }, today), 'OVERDUE');
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'EVIDENCE_REJECTED', Due_Date: '2026-12-01' }, today), 'OVERDUE');
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'PENDING', Due_Date: '2026-12-01' }, today), 'DUE_TODAY');
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'PENDING', Due_Date: '2026-11-30' }, today), 'DUE_TODAY');
  assert.equal(ctx.classifyCycleForDashboard({ Status: 'PENDING', Due_Date: '2026-12-08' }, today), 'UPCOMING');
});

test('normalizeBooleanConfigString and parseBooleanConfig handle Booleans and strings without falsy bugs', () => {
  const { ctx } = createGasContext();
  assert.equal(ctx.normalizeBooleanConfigString(true), 'TRUE');
  assert.equal(ctx.normalizeBooleanConfigString(false), 'FALSE');
  assert.equal(ctx.normalizeBooleanConfigString('true'), 'TRUE');
  assert.equal(ctx.normalizeBooleanConfigString(' FALSE '), 'FALSE');
  assert.equal(ctx.normalizeBooleanConfigString(''), null);
  assert.equal(ctx.normalizeBooleanConfigString('MAYBE'), null);

  assert.equal(ctx.parseBooleanConfig(false, true), false);
  assert.equal(ctx.parseBooleanConfig('FALSE', true), false);
  assert.equal(ctx.parseBooleanConfig(true, false), true);
  assert.equal(ctx.parseBooleanConfig('', true), true);
  assert.equal(ctx.parseBooleanConfig(undefined, false), false);
});
