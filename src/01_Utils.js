/**
 * AlloOps — Utility Functions: IST Timezone, Working Days, Config, Locking, Sheet I/O, Audit & Notification Logs
 */

var IST_OFFSET_MS = 5.5 * 3600 * 1000;
var DAY_NAMES = ['SUN', 'MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT'];

/**
 * Pads a number to 2 digits.
 */
function pad2(n) {
  return n < 10 ? '0' + n : '' + n;
}

/**
 * Returns IST wall-clock components for a Date object without relying on host OS timezone.
 */
function getISTParts(date) {
  var d = date instanceof Date ? date : new Date(date);
  var shifted = new Date(d.getTime() + IST_OFFSET_MS);
  return {
    year: shifted.getUTCFullYear(),
    month: shifted.getUTCMonth() + 1,
    day: shifted.getUTCDate(),
    hour: shifted.getUTCHours(),
    minute: shifted.getUTCMinutes(),
    second: shifted.getUTCSeconds(),
    dayOfWeek: shifted.getUTCDay(),
    dayName: DAY_NAMES[shifted.getUTCDay()]
  };
}

/**
 * Formats a Date as YYYY-MM-DD in Asia/Kolkata.
 */
function formatDateIST(date) {
  var p = getISTParts(date);
  return p.year + '-' + pad2(p.month) + '-' + pad2(p.day);
}

/**
 * Formats a Date as ISO-8601 string with +05:30 offset (YYYY-MM-DDTHH:MM:SS+05:30).
 */
function formatTimestampIST(date) {
  var p = getISTParts(date);
  return (
    p.year + '-' + pad2(p.month) + '-' + pad2(p.day) +
    'T' + pad2(p.hour) + ':' + pad2(p.minute) + ':' + pad2(p.second) + '+05:30'
  );
}

/**
 * Normalizes a Google Sheets date cell (Date object or string) into YYYY-MM-DD (Asia/Kolkata).
 */
function normalizeDateString(val) {
  if (val === null || val === undefined || val === '') return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(val, 'Asia/Kolkata', 'yyyy-MM-dd');
    }
    return formatDateIST(val);
  }
  var s = String(val).trim();
  var m = /^(\d{4}-\d{2}-\d{2})/.exec(s);
  if (m) return m[1];
  var parsed = new Date(s);
  if (!isNaN(parsed.getTime())) {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(parsed, 'Asia/Kolkata', 'yyyy-MM-dd');
    }
    return formatDateIST(parsed);
  }
  return s;
}

/**
 * Normalizes a Google Sheets time cell (Date object, 24h HH:MM[:SS], or 12h H:MM AM/PM) into HH:MM.
 */
function normalizeTimeString(val, fallback) {
  var fb = fallback !== undefined ? fallback : '17:00';
  if (val === null || val === undefined || val === '') return fb;

  if (val instanceof Date && !isNaN(val.getTime())) {
    if (typeof Utilities !== 'undefined' && Utilities.formatDate) {
      return Utilities.formatDate(val, 'Asia/Kolkata', 'HH:mm');
    }
    var p = getISTParts(val);
    return pad2(p.hour) + ':' + pad2(p.minute);
  }

  var s = String(val).trim();
  if (!s) return fb;

  // Match 12-hour format e.g. "5:00 PM" or "11:00 AM"
  var m12 = /^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)$/i.exec(s);
  if (m12) {
    var h12 = parseInt(m12[1], 10);
    var min12 = parseInt(m12[2], 10);
    var ampm = m12[3].toUpperCase();
    if (ampm === 'PM' && h12 < 12) h12 += 12;
    if (ampm === 'AM' && h12 === 12) h12 = 0;
    return pad2(h12) + ':' + pad2(min12);
  }

  // Match 24-hour format e.g. "17:00" or "17:00:00"
  var m24 = /^(\d{1,2}):(\d{2})(?::\d{2})?$/.exec(s);
  if (m24) {
    var h24 = parseInt(m24[1], 10);
    var min24 = parseInt(m24[2], 10);
    if (h24 >= 0 && h24 <= 23 && min24 >= 0 && min24 <= 59) {
      return pad2(h24) + ':' + pad2(min24);
    }
  }

  return fb;
}

/**
 * Parses a YYYY-MM-DD date string (or Date) and optional HH:MM time string (or Date) in IST into a Date object.
 */
function parseDateTimeIST(dateStr, timeStr) {
  var cleanDate = normalizeDateString(dateStr);
  var parts = String(cleanDate || '').trim().split('-');
  if (parts.length !== 3) {
    throw new Error('Invalid date string (expected YYYY-MM-DD): ' + dateStr);
  }
  var y = parseInt(parts[0], 10);
  var m = parseInt(parts[1], 10);
  var d = parseInt(parts[2], 10);

  var hh = 0;
  var mm = 0;
  if (timeStr !== undefined && timeStr !== null && timeStr !== '') {
    var cleanTime = normalizeTimeString(timeStr, '00:00');
    var tParts = cleanTime.split(':');
    hh = parseInt(tParts[0], 10) || 0;
    mm = parseInt(tParts[1], 10) || 0;
  }

  var utcMs = Date.UTC(y, m - 1, d, hh, mm, 0, 0) - IST_OFFSET_MS;
  return new Date(utcMs);
}

/**
 * Adds N calendar days to a YYYY-MM-DD string and returns YYYY-MM-DD in IST.
 */
function addDaysIST(dateStr, days) {
  var dt = parseDateTimeIST(dateStr, '12:00');
  var next = new Date(dt.getTime() + days * 24 * 3600 * 1000);
  return formatDateIST(next);
}

/**
 * Parses working days and holidays from config.
 */
function getCalendarRules(config) {
  var rawWorking = (config && config.WORKING_DAYS) ? config.WORKING_DAYS : 'MON,TUE,WED,THU,FRI';
  var workingSet = {};
  String(rawWorking).split(',').forEach(function (d) {
    var clean = d.trim().toUpperCase();
    if (clean) workingSet[clean] = true;
  });

  var holidaySet = {};
  var rawHolidays = (config && config.HOLIDAYS) ? config.HOLIDAYS : '';
  String(rawHolidays).split(',').forEach(function (h) {
    var clean = h.trim();
    if (clean) holidaySet[clean] = true;
  });

  return {
    workingSet: workingSet,
    holidaySet: holidaySet
  };
}

/**
 * Returns true if YYYY-MM-DD is a configured working day and not a holiday.
 */
function isWorkingDay(dateStr, config) {
  var rules = getCalendarRules(config);
  if (rules.holidaySet[dateStr]) return false;
  var dt = parseDateTimeIST(dateStr, '12:00');
  var dayName = getISTParts(dt).dayName;
  return !!rules.workingSet[dayName];
}

/**
 * Returns the next working day strictly after dateStr (YYYY-MM-DD).
 */
function getNextWorkingDay(dateStr, config) {
  var cursor = dateStr;
  for (var i = 0; i < 60; i++) {
    cursor = addDaysIST(cursor, 1);
    if (isWorkingDay(cursor, config)) {
      return cursor;
    }
  }
  throw new Error('No working day found within 60 days after ' + dateStr);
}

/**
 * Returns dateStr if it is a working day, otherwise the next working day after it.
 */
function getSameOrNextWorkingDay(dateStr, config) {
  if (isWorkingDay(dateStr, config)) return dateStr;
  return getNextWorkingDay(dateStr, config);
}

/**
 * Returns current Date, honoring DEMO_MODE and DEMO_SIMULATED_NOW when configured.
 */
function getNow(config) {
  if (config && String(config.DEMO_MODE).toUpperCase() === 'TRUE' && config.DEMO_SIMULATED_NOW) {
    var sim = new Date(config.DEMO_SIMULATED_NOW);
    if (!isNaN(sim.getTime())) {
      return sim;
    }
  }
  return new Date();
}

/**
 * Gets the active Spreadsheet (allows injection for tests).
 */
function getSpreadsheet(ssOverride) {
  if (ssOverride && typeof ssOverride.getSheetByName === 'function') {
    return ssOverride;
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

/**
 * Reads Configuration sheet into a plain key-value object.
 */
function loadConfig(ss) {
  var spreadsheet = getSpreadsheet(ss);
  var sheet = spreadsheet.getSheetByName(SHEETS.CONFIGURATION);
  var config = {};

  DEFAULT_CONFIG.forEach(function (row) {
    config[row[0]] = row[1];
  });

  if (!sheet) return config;

  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    var k = String(values[i][0] || '').trim();
    if (k) {
      var rawVal = values[i][1];
      if (rawVal instanceof Date) {
        if (k === 'TASK_DEADLINE_TIME' || k === 'EMPLOYEE_REMINDER_TIME' || k === 'RESOLUTION_DEADLINE_TIME') {
          config[k] = normalizeTimeString(rawVal, config[k] || '');
        } else {
          config[k] = formatTimestampIST(rawVal);
        }
      } else {
        config[k] = rawVal === null || rawVal === undefined ? '' : String(rawVal).trim();
      }
    }
  }
  return config;
}

/**
 * Updates or inserts a configuration key in Configuration sheet.
 */
function setConfigValue(ss, key, value, description) {
  var spreadsheet = getSpreadsheet(ss);
  var sheet = spreadsheet.getSheetByName(SHEETS.CONFIGURATION);
  if (!sheet) throw new Error('Configuration sheet not found. Run setupSystem() first.');

  var values = sheet.getDataRange().getValues();
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0] || '').trim() === key) {
      sheet.getRange(i + 1, 2).setValue(String(value));
      if (description !== undefined) {
        sheet.getRange(i + 1, 3).setValue(String(description));
      }
      return;
    }
  }
  sheet.appendRow([key, String(value), description || '']);
}

/**
 * Generates a deterministic Cycle_ID from Task_ID, Period_Key, and Demo flag.
 */
function generateDeterministicCycleId(taskId, periodKey, isDemo) {
  var prefix = isDemo ? 'DEMO-' : '';
  return prefix + taskId + '-' + periodKey;
}

/**
 * Generates a deterministic 6-character alphanumeric verification code from a Cycle_ID.
 */
function generateVerificationCode(cycleId) {
  var hash = 5381;
  var str = String(cycleId || '');
  for (var i = 0; i < str.length; i++) {
    hash = ((hash << 5) + hash) + str.charCodeAt(i);
    hash = hash & 0x7fffffff;
  }
  var alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  var code = '';
  var val = hash;
  for (var j = 0; j < 6; j++) {
    code += alphabet[val % alphabet.length];
    val = Math.floor(val / alphabet.length) + j + 7;
  }
  return 'AO-' + code;
}

/**
 * Safely returns the current user's email if available, otherwise 'system/anonymous'.
 */
function getCurrentActorEmail() {
  try {
    if (typeof Session !== 'undefined' && Session.getActiveUser) {
      var email = Session.getActiveUser().getEmail();
      if (email && String(email).trim()) {
        return String(email).trim();
      }
    }
  } catch (e) {
    // Consumer Gmail accounts or simple triggers may not expose user email
  }
  return 'system/anonymous';
}

var _scriptLockDepth = 0;
var _memoryScriptProps = {};

/**
 * Executes fn() inside a ScriptLock to prevent concurrent race conditions.
 * Reentrant within the same execution: inner calls reuse the held lock without premature release.
 */
function withScriptLock(fn, timeoutMs) {
  if (_scriptLockDepth > 0) {
    _scriptLockDepth++;
    try {
      return fn();
    } finally {
      _scriptLockDepth--;
    }
  }

  var waitMs = timeoutMs || 15000;
  if (typeof LockService === 'undefined' || !LockService.getScriptLock) {
    _scriptLockDepth++;
    try {
      return fn();
    } finally {
      _scriptLockDepth--;
    }
  }

  var lock = LockService.getScriptLock();
  var acquired = lock.tryLock(waitMs);
  if (!acquired) {
    throw new Error('System is busy processing another request. Please try again in a few seconds.');
  }
  _scriptLockDepth++;
  try {
    return fn();
  } finally {
    _scriptLockDepth--;
    try {
      lock.releaseLock();
    } catch (e) {
      // Ignore release errors
    }
  }
}

function getScriptProp_(key) {
  try {
    if (typeof PropertiesService !== 'undefined' && PropertiesService.getScriptProperties) {
      return PropertiesService.getScriptProperties().getProperty(key);
    }
  } catch (e) {}
  return _memoryScriptProps.hasOwnProperty(key) ? _memoryScriptProps[key] : null;
}

function setScriptProp_(key, val) {
  try {
    if (typeof PropertiesService !== 'undefined' && PropertiesService.getScriptProperties) {
      PropertiesService.getScriptProperties().setProperty(key, String(val));
      return;
    }
  } catch (e) {}
  _memoryScriptProps[key] = String(val);
}

/**
 * Reads a sheet with header row 1 into an array of { _rowIndex, ...fields }.
 */
function readSheetObjects(sheet) {
  if (!sheet) return [];
  var values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];
  var headers = values[0];
  var result = [];
  for (var r = 1; r < values.length; r++) {
    var row = values[r];
    var isEmpty = row.every(function (cell) {
      return cell === '' || cell === null || cell === undefined;
    });
    if (isEmpty) continue;
    var obj = { _rowIndex: r + 1 };
    for (var c = 0; c < headers.length; c++) {
      obj[headers[c]] = row[c];
    }
    result.push(obj);
  }
  return result;
}

/**
 * Writes an object back to a specific 1-based rowIndex using headers order.
 */
function writeSheetRowByIndex(sheet, headers, rowIndex, obj) {
  var rowValues = headers.map(function (h) {
    return obj[h] === undefined || obj[h] === null ? '' : obj[h];
  });
  sheet.getRange(rowIndex, 1, 1, headers.length).setValues([rowValues]);
}

/**
 * Appends an object as a new row using headers order.
 */
function appendSheetObject(sheet, headers, obj) {
  var rowValues = headers.map(function (h) {
    return obj[h] === undefined || obj[h] === null ? '' : obj[h];
  });
  sheet.appendRow(rowValues);
}

/**
 * Generates a unique ID with prefix for logs.
 */
function generateLogId(prefix) {
  var ts = new Date().getTime().toString(36).toUpperCase();
  var rand = Math.floor(Math.random() * 1679616).toString(36).toUpperCase();
  while (rand.length < 4) rand = '0' + rand;
  return prefix + '-' + ts + '-' + rand;
}

/**
 * Appends an immutable entry to Audit_Log.
 */
function appendAuditLog(ss, actor, action, targetType, targetId, details, isDemo, config) {
  var spreadsheet = getSpreadsheet(ss);
  var sheet = spreadsheet.getSheetByName(SHEETS.AUDIT_LOG);
  if (!sheet) return;
  var now = getNow(config || loadConfig(spreadsheet));
  appendSheetObject(sheet, HEADERS.AUDIT_LOG, {
    Audit_ID: generateLogId('AUD'),
    Timestamp: formatTimestampIST(now),
    Actor: actor || getCurrentActorEmail(),
    Action: action,
    Target_Type: targetType,
    Target_ID: targetId,
    Details: typeof details === 'string' ? details : JSON.stringify(details || {}),
    Is_Demo: isDemo ? 'TRUE' : 'FALSE'
  });
}

/**
 * Appends an entry to Notification_Log.
 */
function appendNotificationLog(ss, entry, config) {
  var spreadsheet = getSpreadsheet(ss);
  var sheet = spreadsheet.getSheetByName(SHEETS.NOTIFICATION_LOG);
  if (!sheet) return;
  var now = getNow(config || loadConfig(spreadsheet));
  appendSheetObject(sheet, HEADERS.NOTIFICATION_LOG, {
    Log_ID: generateLogId('NTF'),
    Timestamp: formatTimestampIST(now),
    Event_Type: entry.Event_Type || '',
    Cycle_ID: entry.Cycle_ID || '',
    Recipient: entry.Recipient || '',
    Subject: entry.Subject || '',
    Status: entry.Status || '',
    Error_Message: entry.Error_Message || '',
    Attempt_Count: entry.Attempt_Count || 1,
    Is_Demo: entry.Is_Demo ? 'TRUE' : 'FALSE'
  });
}

/**
 * Validates an email address format.
 */
function isValidEmail(email) {
  if (!email) return false;
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email).trim());
}

/**
 * Parses a comma-separated email list and returns valid trimmed emails.
 */
function parseEmailList(raw) {
  if (!raw) return [];
  return String(raw)
    .split(',')
    .map(function (e) { return e.trim(); })
    .filter(function (e) { return isValidEmail(e); });
}

/**
 * Shared timezone-aware (Asia/Kolkata) cycle classifier for Employee & Manager dashboards.
 * Returns: 'COMPLETED' | 'EVIDENCE_PENDING' | 'OVERDUE' | 'DUE_TODAY' | 'UPCOMING'
 */
function classifyCycleForDashboard(cycle, todayStr) {
  var status = String((cycle && cycle.Status) || '').trim();
  if (status === CYCLE_STATUS.COMPLETED || status === CYCLE_STATUS.EVIDENCE_VERIFIED) {
    return 'COMPLETED';
  }
  if (status === CYCLE_STATUS.EVIDENCE_SUBMITTED) {
    return 'EVIDENCE_PENDING';
  }
  if (status === CYCLE_STATUS.OVERDUE || status === CYCLE_STATUS.EVIDENCE_REJECTED) {
    return 'OVERDUE';
  }
  var dueDate = normalizeDateString(cycle && cycle.Due_Date);
  if (dueDate && todayStr && dueDate > todayStr) {
    return 'UPCOMING';
  }
  return 'DUE_TODAY';
}

/**
 * Centralized Overdue Evidence Verification Policy resolver.
 * Covers ALL overdue task types (SELF_CONFIRMATION, TICKET_ID, EVIDENCE_REQUIRED).
 * Never downgrades already-upgraded cycles or alters completed/submitted cycles.
 */
function resolveEffectiveProofRequirement(cycle, config, nowDate) {
  var storedProof = String((cycle && cycle.Proof_Type) || '').trim().toUpperCase();
  var originalProof = String((cycle && (cycle.Original_Proof_Type || cycle.Proof_Type)) || '').trim().toUpperCase();
  var alreadyUpgraded = String((cycle && cycle.Overdue_Evidence_Required) || '').toUpperCase() === 'TRUE';
  var requireOnOverdue = String(
    (config && config.REQUIRE_EVIDENCE_ON_OVERDUE !== undefined && config.REQUIRE_EVIDENCE_ON_OVERDUE !== '')
      ? config.REQUIRE_EVIDENCE_ON_OVERDUE
      : 'TRUE'
  ).toUpperCase() === 'TRUE';

  var status = String((cycle && cycle.Status) || '').trim();
  var isTerminalOrSubmitted = (
    status === CYCLE_STATUS.COMPLETED ||
    status === CYCLE_STATUS.EVIDENCE_VERIFIED ||
    status === CYCLE_STATUS.EVIDENCE_SUBMITTED
  );

  // Already-upgraded cycles never downgrade even if policy is switched to FALSE
  if (alreadyUpgraded) {
    if (originalProof === PROOF_TYPE.TICKET_ID || storedProof === PROOF_TYPE.TICKET_ID) {
      return {
        originalProofType: originalProof || PROOF_TYPE.TICKET_ID,
        effectiveProofType: PROOF_TYPE.TICKET_ID_AND_EVIDENCE,
        requiresTicketId: true,
        requiresEvidence: true,
        isOverdueEvidenceUpgrade: true,
        needsPersistUpgrade: false
      };
    }
    return {
      originalProofType: originalProof || PROOF_TYPE.SELF_CONFIRMATION,
      effectiveProofType: PROOF_TYPE.EVIDENCE_REQUIRED,
      requiresTicketId: false,
      requiresEvidence: true,
      isOverdueEvidenceUpgrade: true,
      needsPersistUpgrade: false
    };
  }

  if (storedProof === PROOF_TYPE.EVIDENCE_REQUIRED) {
    return {
      originalProofType: originalProof || PROOF_TYPE.EVIDENCE_REQUIRED,
      effectiveProofType: PROOF_TYPE.EVIDENCE_REQUIRED,
      requiresTicketId: false,
      requiresEvidence: true,
      isOverdueEvidenceUpgrade: originalProof === PROOF_TYPE.SELF_CONFIRMATION,
      needsPersistUpgrade: false
    };
  }

  if (isTerminalOrSubmitted) {
    return {
      originalProofType: originalProof || storedProof,
      effectiveProofType: storedProof,
      requiresTicketId: storedProof === PROOF_TYPE.TICKET_ID,
      requiresEvidence: false,
      isOverdueEvidenceUpgrade: false,
      needsPersistUpgrade: false
    };
  }

  var now = nowDate instanceof Date ? nowDate : getNow(config);
  var isMarkedOverdue = (status === CYCLE_STATUS.OVERDUE || status === CYCLE_STATUS.EVIDENCE_REJECTED);
  var dueDt = (cycle && cycle.Due_Timestamp) ? new Date(cycle.Due_Timestamp) : null;
  var isPastDeadline = !!(dueDt && !isNaN(dueDt.getTime()) && now.getTime() > dueDt.getTime());

  if (requireOnOverdue && (isMarkedOverdue || isPastDeadline)) {
    if (storedProof === PROOF_TYPE.TICKET_ID) {
      return {
        originalProofType: originalProof || PROOF_TYPE.TICKET_ID,
        effectiveProofType: PROOF_TYPE.TICKET_ID_AND_EVIDENCE,
        requiresTicketId: true,
        requiresEvidence: true,
        isOverdueEvidenceUpgrade: true,
        needsPersistUpgrade: true
      };
    }
    if (storedProof === PROOF_TYPE.SELF_CONFIRMATION) {
      return {
        originalProofType: originalProof || PROOF_TYPE.SELF_CONFIRMATION,
        effectiveProofType: PROOF_TYPE.EVIDENCE_REQUIRED,
        requiresTicketId: false,
        requiresEvidence: true,
        isOverdueEvidenceUpgrade: true,
        needsPersistUpgrade: true
      };
    }
  }

  return {
    originalProofType: originalProof || storedProof,
    effectiveProofType: storedProof,
    requiresTicketId: storedProof === PROOF_TYPE.TICKET_ID,
    requiresEvidence: false,
    isOverdueEvidenceUpgrade: false,
    needsPersistUpgrade: false
  };
}

/**
 * Resolves the authenticated user's role context (fail-closed for unknown/anonymous users).
 * Returns { isAuthenticated, email, isManager, isEmployee, isDualRole, role, assignedEmployeeNames }.
 */
function getUserRoleContext(actorEmail, ssOverride) {
  var email = actorEmail !== undefined ? actorEmail : getCurrentActorEmail();
  var cleanEmail = String(email || '').trim().toLowerCase();
  if (!cleanEmail || cleanEmail === 'system/anonymous') {
    return {
      isAuthenticated: false,
      email: '',
      isManager: false,
      isEmployee: false,
      isDualRole: false,
      role: 'UNAUTHENTICATED',
      assignedEmployeeNames: []
    };
  }

  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var managerEmails = [];
  if (config.MANAGER_EMAIL && isValidEmail(config.MANAGER_EMAIL)) {
    managerEmails.push(String(config.MANAGER_EMAIL).trim().toLowerCase());
  }
  parseEmailList(config.LEADERSHIP_EMAILS).forEach(function (e) {
    var lower = e.toLowerCase();
    if (managerEmails.indexOf(lower) === -1) managerEmails.push(lower);
  });

  var isManager = managerEmails.indexOf(cleanEmail) !== -1;

  var assignedEmployeeNames = [];
  var seenNames = {};
  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  if (tmSheet) {
    var tasks = readSheetObjects(tmSheet);
    tasks.forEach(function (t) {
      var empEmail = String(t.Employee_Email || '').trim().toLowerCase();
      if (empEmail && empEmail === cleanEmail) {
        var empName = String(t.Assigned_To || '').trim();
        if (empName && !seenNames[empName]) {
          seenNames[empName] = true;
          assignedEmployeeNames.push(empName);
        }
      }
    });
  }

  var isEmployee = assignedEmployeeNames.length > 0;
  var isDualRole = isManager && isEmployee;
  var role = 'UNAUTHORIZED';
  if (isDualRole) role = 'DUAL';
  else if (isManager) role = 'MANAGER';
  else if (isEmployee) role = 'EMPLOYEE';

  return {
    isAuthenticated: true,
    email: cleanEmail,
    isManager: isManager,
    isEmployee: isEmployee,
    isDualRole: isDualRole,
    role: role,
    assignedEmployeeNames: assignedEmployeeNames
  };
}

if (typeof module !== 'undefined') {
  module.exports = {
    IST_OFFSET_MS: IST_OFFSET_MS,
    DAY_NAMES: DAY_NAMES,
    pad2: pad2,
    getISTParts: getISTParts,
    formatDateIST: formatDateIST,
    formatTimestampIST: formatTimestampIST,
    normalizeDateString: normalizeDateString,
    normalizeTimeString: normalizeTimeString,
    parseDateTimeIST: parseDateTimeIST,
    addDaysIST: addDaysIST,
    getCalendarRules: getCalendarRules,
    isWorkingDay: isWorkingDay,
    getNextWorkingDay: getNextWorkingDay,
    getSameOrNextWorkingDay: getSameOrNextWorkingDay,
    getNow: getNow,
    getSpreadsheet: getSpreadsheet,
    loadConfig: loadConfig,
    setConfigValue: setConfigValue,
    generateDeterministicCycleId: generateDeterministicCycleId,
    generateVerificationCode: generateVerificationCode,
    getCurrentActorEmail: getCurrentActorEmail,
    withScriptLock: withScriptLock,
    getScriptProp_: getScriptProp_,
    setScriptProp_: setScriptProp_,
    readSheetObjects: readSheetObjects,
    writeSheetRowByIndex: writeSheetRowByIndex,
    appendSheetObject: appendSheetObject,
    generateLogId: generateLogId,
    appendAuditLog: appendAuditLog,
    appendNotificationLog: appendNotificationLog,
    isValidEmail: isValidEmail,
    parseEmailList: parseEmailList,
    classifyCycleForDashboard: classifyCycleForDashboard,
    resolveEffectiveProofRequirement: resolveEffectiveProofRequirement,
    getUserRoleContext: getUserRoleContext
  };
}
