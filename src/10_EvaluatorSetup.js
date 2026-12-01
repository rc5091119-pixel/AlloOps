/**
 * AlloOps — Isolated Evaluator Setup Wizard (Submission Copy Only)
 *
 * Security model:
 * - Evaluator initialization is bound to server-side ScriptProperties:
 *   ALLOOPS_EVALUATOR_MODE_ENABLED === 'TRUE' AND
 *   ALLOOPS_SUBMISSION_SPREADSHEET_ID === ss.getId().
 * - Enabling evaluator mode requires an already-authorized Manager (never enabled
 *   automatically by Editor access or an editable Configuration cell).
 * - Unauthenticated/anonymous users are always rejected.
 */

var EVALUATOR_PROPS = {
  ENABLED: 'ALLOOPS_EVALUATOR_MODE_ENABLED',
  BOUND_SS_ID: 'ALLOOPS_SUBMISSION_SPREADSHEET_ID',
  FOLDER_ISOLATED: 'ALLOOPS_EVAL_FOLDER_ISOLATED'
};

function getSpreadsheetIdSafe_(ss) {
  try {
    if (ss && typeof ss.getId === 'function') {
      return String(ss.getId() || '').trim();
    }
  } catch (e) {}
  return '';
}

/**
 * Returns true ONLY when evaluator mode is explicitly enabled in ScriptProperties
 * AND bound to the current spreadsheet's ID (prevents accidental activation on
 * the original production spreadsheet or unconfigured copies).
 */
function isEvaluatorModeActive_(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var enabled = String(getScriptProp_(EVALUATOR_PROPS.ENABLED) || '').toUpperCase() === 'TRUE';
  if (!enabled) return false;
  var boundId = String(getScriptProp_(EVALUATOR_PROPS.BOUND_SS_ID) || '').trim();
  var currentId = getSpreadsheetIdSafe_(ss);
  return !!(boundId && currentId && boundId === currentId);
}

/**
 * Menu-visibility helper for simple onOpen() triggers.
 * In Google Apps Script AuthMode.LIMITED, PropertiesService.getScriptProperties()
 * can throw for external Editors; when that happens, falls back to the non-authoritative
 * EVALUATOR_SUBMISSION_COPY_ID hint so the menu item still renders, while server-side
 * showEvaluatorWizard()/initializeEvaluatorEnvironment() strictly enforce ScriptProperties.
 */
function isEvaluatorMenuVisible_(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var currentId = getSpreadsheetIdSafe_(ss);
  if (!currentId) return false;

  try {
    if (typeof PropertiesService !== 'undefined' && PropertiesService.getScriptProperties) {
      var props = PropertiesService.getScriptProperties();
      var enabled = String(props.getProperty(EVALUATOR_PROPS.ENABLED) || '').toUpperCase() === 'TRUE';
      var boundId = String(props.getProperty(EVALUATOR_PROPS.BOUND_SS_ID) || '').trim();
      return !!(enabled && boundId && boundId === currentId);
    }
  } catch (e) {
    // AuthMode.LIMITED in simple onOpen(): fall back to Configuration hint for menu rendering only
    try {
      var cfg = loadConfig(ss);
      var hintId = String(cfg.EVALUATOR_SUBMISSION_COPY_ID || '').trim();
      return !!(hintId && hintId === currentId);
    } catch (cfgErr) {
      return false;
    }
  }
  return isEvaluatorModeActive_(ss);
}

/**
 * Explicitly designates the current spreadsheet copy as an Evaluator Submission Copy.
 * Restricted to the already-authorized Manager of the spreadsheet.
 */
function enableSubmissionEvaluatorMode(ssOverride) {
  return withScriptLock(function () {
    var ss = getSpreadsheet(ssOverride);
    var actor = getCurrentActorEmail();
    var config = getTrustedAuthConfig_(ss);
    assertManagerAuthorized_(ss, 'ENABLE_EVALUATOR_MODE', actor, config);

    var ssId = getSpreadsheetIdSafe_(ss);
    if (!ssId) {
      throw new Error('Cannot bind evaluator mode: Spreadsheet ID unavailable.');
    }

    setScriptProp_(EVALUATOR_PROPS.ENABLED, 'TRUE');
    setScriptProp_(EVALUATOR_PROPS.BOUND_SS_ID, ssId);
    setScriptProp_(EVALUATOR_PROPS.FOLDER_ISOLATED, 'FALSE');

    // Enforce safe DRY_RUN_MODE=TRUE default and store non-authoritative menu hint
    setConfigValue(ss, 'DRY_RUN_MODE', 'TRUE');
    setConfigValue(ss, 'EVALUATOR_SUBMISSION_COPY_ID', ssId, 'Submission copy ID hint for onOpen menu rendering (security enforced via ScriptProperties)');

    appendAuditLog(
      ss,
      actor,
      'EVALUATOR_MODE_ENABLED',
      'SYSTEM',
      ssId,
      { boundSpreadsheetId: ssId, dryRunDefault: 'TRUE' },
      false,
      loadConfig(ss)
    );

    return { ok: true, boundSpreadsheetId: ssId, dryRunMode: 'TRUE' };
  });
}

function assertEvaluatorWizardAuthorized_(ss, actor) {
  if (!isEvaluatorModeActive_(ss)) {
    throw new Error('Evaluator Setup Wizard is disabled on this spreadsheet. It is only available on an explicitly designated submission copy.');
  }
  var cleanActor = String(actor || '').trim();
  if (!cleanActor || cleanActor === 'system/anonymous' || !isValidEmail(cleanActor)) {
    throw new Error(
      'Authentication required: Google Apps Script could not identify your Google account email. ' +
      'If you are using a consumer @gmail.com account or multiple signed-in Google profiles, ' +
      'open this submission spreadsheet in an Incognito window signed into a single Google account, ' +
      'authorize the script when prompted, and re-open AlloOps > Open Evaluator Setup Wizard.'
    );
  }
  return cleanActor;
}

/**
 * Creates a separate Drive evidence folder for the submission copy so evidence
 * uploads never mix with the original spreadsheet's Drive folder.
 */
function createSeparateSubmissionEvidenceFolder_(ss, config) {
  var ssId = getSpreadsheetIdSafe_(ss);
  var shortId = ssId ? ssId.slice(-6) : 'EVAL';
  var folderName = 'AlloOps_Evidence_Eval_' + shortId;

  if (typeof Drive !== 'undefined' && Drive.Files && Drive.Files.create) {
    var created = Drive.Files.create({
      name: folderName,
      mimeType: 'application/vnd.google-apps.folder'
    }, null, { fields: 'id, name' });
    if (created && created.id) {
      setConfigValue(ss, 'EVIDENCE_FOLDER_ID', created.id);
      setScriptProp_(EVALUATOR_PROPS.FOLDER_ISOLATED, 'TRUE');
      return created.id;
    }
  }
  if (typeof DriveApp !== 'undefined' && DriveApp.createFolder) {
    var f = DriveApp.createFolder(folderName);
    var fid = f.getId();
    setConfigValue(ss, 'EVIDENCE_FOLDER_ID', fid);
    setScriptProp_(EVALUATOR_PROPS.FOLDER_ISOLATED, 'TRUE');
    return fid;
  }
  return (config && config.EVIDENCE_FOLDER_ID) || '';
}

/**
 * Returns current evaluation configuration & trigger ownership info for EvaluatorWizard.html.
 */
function getEvaluatorWizardData(ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var actor = assertEvaluatorWizardAuthorized_(ss, getCurrentActorEmail());
  var config = loadConfig(ss);
  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var tasks = tmSheet ? readSheetObjects(tmSheet) : [];

  var empMap = {};
  tasks.forEach(function (t) {
    var name = String(t.Assigned_To || '').trim();
    var email = String(t.Employee_Email || '').trim();
    if (name && !empMap[name]) {
      empMap[name] = email;
    }
  });

  var triggerCount = 0;
  try {
    if (typeof ScriptApp !== 'undefined' && ScriptApp.getProjectTriggers) {
      triggerCount = ScriptApp.getProjectTriggers().length;
    }
  } catch (e) {}

  return {
    actorEmail: actor,
    spreadsheetId: getSpreadsheetIdSafe_(ss),
    managerEmail: String(config.MANAGER_EMAIL || ''),
    leadershipEmails: String(config.LEADERSHIP_EMAILS || ''),
    dryRunMode: parseBooleanConfig(config.DRY_RUN_MODE, true),
    demoMode: parseBooleanConfig(config.DEMO_MODE, false),
    evidenceFolderId: String(config.EVIDENCE_FOLDER_ID || ''),
    folderIsolated: String(getScriptProp_(EVALUATOR_PROPS.FOLDER_ISOLATED) || '').toUpperCase() === 'TRUE',
    installedTriggerCount: triggerCount,
    employeeEmails: {
      'Employee A': empMap['Employee A'] || actor,
      'Employee B': empMap['Employee B'] || actor,
      'Employee C': empMap['Employee C'] || actor
    }
  };
}

/**
 * Initializes/updates the designated submission copy for an evaluator without
 * deleting or resetting existing task records, completion history, notification logs,
 * or audit logs.
 */
function initializeEvaluatorEnvironment(payload, ssOverride) {
  return withScriptLock(function () {
    var ss = getSpreadsheet(ssOverride);
    var actor = assertEvaluatorWizardAuthorized_(ss, getCurrentActorEmail());
    var req = payload || {};

    var managerEmail = String(req.managerEmail || actor).trim();
    if (!isValidEmail(managerEmail)) {
      throw new Error('Invalid Manager Email: ' + managerEmail);
    }

    var rawLeadership = String(req.leadershipEmails !== undefined ? req.leadershipEmails : managerEmail).trim();
    var leadershipList = [];
    if (rawLeadership) {
      var parts = rawLeadership.split(',');
      for (var i = 0; i < parts.length; i++) {
        var p = String(parts[i] || '').trim();
        if (!p || !isValidEmail(p)) {
          throw new Error('Invalid Leadership Email address: ' + (p || '(empty)'));
        }
        leadershipList.push(p);
      }
    } else {
      leadershipList.push(managerEmail);
    }

    var empMap = req.employeeEmails || {};
    var resolvedEmpEmails = {};
    ['Employee A', 'Employee B', 'Employee C'].forEach(function (empName) {
      var candidate = String(empMap[empName] !== undefined ? empMap[empName] : actor).trim();
      if (!isValidEmail(candidate)) {
        throw new Error('Invalid email for ' + empName + ': ' + candidate);
      }
      resolvedEmpEmails[empName] = candidate;
    });

    // DRY_RUN_MODE defaults to TRUE; real emails require explicit enableRealEmails + confirmRealEmails
    var wantsRealEmails = (req.enableRealEmails === true && req.confirmRealEmails === true);
    var dryRunStr = wantsRealEmails ? 'FALSE' : 'TRUE';

    // 1. Update Configuration & trusted pre-edit auth state
    setConfigValue(ss, 'MANAGER_EMAIL', managerEmail);
    setConfigValue(ss, 'LEADERSHIP_EMAILS', leadershipList.join(', '));
    setConfigValue(ss, 'DRY_RUN_MODE', dryRunStr);
    syncTrustedAuthState_(ss);

    // 2. Ensure a separate Drive evidence folder for this submission copy
    var cfgNow = loadConfig(ss);
    var folderIsolated = String(getScriptProp_(EVALUATOR_PROPS.FOLDER_ISOLATED) || '').toUpperCase() === 'TRUE';
    var evidenceFolderId = cfgNow.EVIDENCE_FOLDER_ID || '';
    if (!folderIsolated || req.createSeparateEvidenceFolder === true || !evidenceFolderId) {
      evidenceFolderId = createSeparateSubmissionEvidenceFolder_(ss, cfgNow);
    }

    // 3. Assign demonstration tasks in Task_Master to the evaluator's chosen employee emails
    var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
    if (!tmSheet) throw new Error('Task_Master sheet not found. Run setupSystem() first.');
    var tasks = readSheetObjects(tmSheet);
    var nowStr = formatTimestampIST(new Date());
    var updatedTaskIds = [];

    tasks.forEach(function (t) {
      var empName = String(t.Assigned_To || '').trim();
      if (resolvedEmpEmails[empName] && String(t.Employee_Email || '').trim() !== resolvedEmpEmails[empName]) {
        t.Employee_Email = resolvedEmpEmails[empName];
        t.Updated_At = nowStr;
        writeSheetRowByIndex(tmSheet, HEADERS.TASK_MASTER, t._rowIndex, t);
        updatedTaskIds.push(t.Task_ID);
      }
    });

    // 4. Sync eligible untouched cycles using existing validated assignment service
    var syncRes = syncEmployeeAssignmentsInternal_(managerEmail, ss);

    // 5. Idempotently install triggers under the evaluator's Google account if requested
    var triggerInfo = { installed: false, owner: actor };
    if (req.installTriggers === true) {
      if (typeof ScriptApp !== 'undefined' && ScriptApp.getProjectTriggers) {
        removeTriggers();
        ScriptApp.newTrigger('scheduledRunSLAMonitor').timeBased().everyMinutes(15).create();
        ScriptApp.newTrigger('scheduledGenerateCycles').timeBased().atHour(8).nearMinute(30).everyDays(1).inTimezone('Asia/Kolkata').create();
        triggerInfo.installed = true;
      }
    }

    if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
    if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);
    if (typeof rebuildAlloOpsMenu_ === 'function') {
      try { rebuildAlloOpsMenu_(ss); } catch (menuErr) {}
    }

    appendAuditLog(
      ss,
      actor,
      'EVALUATOR_SETUP_COMPLETED',
      'SYSTEM',
      getSpreadsheetIdSafe_(ss),
      {
        managerEmail: managerEmail,
        leadershipEmails: leadershipList.join(', '),
        employeeEmails: resolvedEmpEmails,
        dryRunMode: dryRunStr,
        evidenceFolderId: evidenceFolderId,
        updatedTaskIds: updatedTaskIds,
        syncedCycleCount: syncRes.syncedCount,
        triggersInstalled: triggerInfo.installed,
        triggerOwner: actor
      },
      false,
      loadConfig(ss)
    );

    return {
      ok: true,
      actorEmail: actor,
      managerEmail: managerEmail,
      leadershipEmails: leadershipList.join(', '),
      employeeEmails: resolvedEmpEmails,
      dryRunMode: dryRunStr,
      evidenceFolderId: evidenceFolderId,
      updatedTaskIds: updatedTaskIds,
      syncedCycleCount: syncRes.syncedCount,
      triggersInstalled: triggerInfo.installed,
      triggerOwner: actor
    };
  });
}

if (typeof module !== 'undefined') {
  module.exports = {
    EVALUATOR_PROPS: EVALUATOR_PROPS,
    isEvaluatorModeActive_: isEvaluatorModeActive_,
    isEvaluatorMenuVisible_: isEvaluatorMenuVisible_,
    enableSubmissionEvaluatorMode: enableSubmissionEvaluatorMode,
    getEvaluatorWizardData: getEvaluatorWizardData,
    initializeEvaluatorEnvironment: initializeEvaluatorEnvironment
  };
}
