/**
 * AlloOps — Idempotent System Initialization (setupSystem)
 */

/**
 * Initializes all 7 sheets, headers, default configuration, sample tasks,
 * formatting, data validation, and Drive evidence folder without overwriting existing data.
 */
function setupSystem(ssOverride) {
  return withScriptLock(function () {
    var ss = getSpreadsheet(ssOverride);
    var nowStr = formatTimestampIST(new Date());

    // 1. Ensure all required sheets exist in logical order
    var orderedNames = [
      SHEETS.EMPLOYEE_DASHBOARD,
      SHEETS.MANAGER_DASHBOARD,
      SHEETS.TASK_MASTER,
      SHEETS.TASK_CYCLES,
      SHEETS.NOTIFICATION_LOG,
      SHEETS.AUDIT_LOG,
      SHEETS.CONFIGURATION
    ];

    var createdSheets = [];
    orderedNames.forEach(function (name) {
      var sh = ss.getSheetByName(name);
      if (!sh) {
        sh = ss.insertSheet(name);
        createdSheets.push(name);
      }
    });

    // 2. Initialize headers on data sheets (only if row 1 is empty)
    initDataSheetHeaders_(ss.getSheetByName(SHEETS.TASK_MASTER), HEADERS.TASK_MASTER);
    initDataSheetHeaders_(ss.getSheetByName(SHEETS.TASK_CYCLES), HEADERS.TASK_CYCLES);
    initDataSheetHeaders_(ss.getSheetByName(SHEETS.NOTIFICATION_LOG), HEADERS.NOTIFICATION_LOG);
    initDataSheetHeaders_(ss.getSheetByName(SHEETS.AUDIT_LOG), HEADERS.AUDIT_LOG);
    initDataSheetHeaders_(ss.getSheetByName(SHEETS.CONFIGURATION), HEADERS.CONFIGURATION);

    // 3. Seed & migrate Configuration (idempotent: only add missing keys, apply boolean dropdowns)
    var configSheet = ss.getSheetByName(SHEETS.CONFIGURATION);
    migrateMissingConfigInternal_(ss, getCurrentActorEmail());
    formatHeaderRow_(configSheet, HEADERS.CONFIGURATION.length);

    // 4. Seed Task_Master (only if no task rows exist yet)
    var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
    if (tmSheet.getLastRow() <= 1) {
      DEFAULT_TASKS.forEach(function (taskRow) {
        var rowCopy = taskRow.slice();
        rowCopy[12] = nowStr; // Created_At
        rowCopy[13] = nowStr; // Updated_At
        tmSheet.appendRow(rowCopy);
      });
    } else {
      // Non-destructively backfill blank Action_Window_Days on existing Task_Master rows
      var existingTasks = readSheetObjects(tmSheet);
      existingTasks.forEach(function (task) {
        var rawWin = String(task.Action_Window_Days || '').trim();
        if (!rawWin && typeof getEffectiveActionWindowDays === 'function') {
          task.Action_Window_Days = String(getEffectiveActionWindowDays(task));
          writeSheetRowByIndex(tmSheet, HEADERS.TASK_MASTER, task._rowIndex, task);
        }
      });
    }
    applyTaskMasterValidationAndFormat_(tmSheet);

    // 5. Format Task_Cycles, Notification_Log, Audit_Log
    formatHeaderRow_(ss.getSheetByName(SHEETS.TASK_CYCLES), HEADERS.TASK_CYCLES.length);
    applyTaskCyclesConditionalFormatting_(ss.getSheetByName(SHEETS.TASK_CYCLES));
    formatHeaderRow_(ss.getSheetByName(SHEETS.NOTIFICATION_LOG), HEADERS.NOTIFICATION_LOG.length);
    formatHeaderRow_(ss.getSheetByName(SHEETS.AUDIT_LOG), HEADERS.AUDIT_LOG.length);

    // 6. Ensure Drive evidence folder exists if DriveApp is available and config is blank
    var config = loadConfig(ss);
    if (typeof syncTrustedAuthState_ === 'function') {
      syncTrustedAuthState_(ss, config);
    }
    if (!config.EVIDENCE_FOLDER_ID && typeof DriveApp !== 'undefined') {
      try {
        var folder = ensureEvidenceFolder_(ss, config);
        if (folder) {
          setConfigValue(ss, 'EVIDENCE_FOLDER_ID', folder.getId());
          config.EVIDENCE_FOLDER_ID = folder.getId();
        }
      } catch (e) {
        // DriveApp might not be authorized yet during initial dry setup
      }
    }

    // 7. Generate initial cycles for active tasks (idempotent, reuses held lock)
    if (typeof generateCyclesForAllTasksInternal_ === 'function') {
      generateCyclesForAllTasksInternal_(ss);
    }

    // 8. Build / refresh Employee_Dashboard and Manager_Dashboard
    if (typeof refreshEmployeeDashboard === 'function') {
      refreshEmployeeDashboard(ss);
    }
    if (typeof refreshManagerDashboard === 'function') {
      refreshManagerDashboard(ss);
    }

    // 9. Apply warning-only protections to system-managed sheets (idempotent)
    applySystemProtections_(ss);

    // 9. Audit log
    appendAuditLog(
      ss,
      getCurrentActorEmail(),
      'SYSTEM_SETUP',
      'SYSTEM',
      'ALLOOPS',
      { createdSheets: createdSheets, version: config.SYSTEM_VERSION || '1.0.0' },
      false,
      config
    );

    return {
      ok: true,
      createdSheets: createdSheets,
      message: 'AlloOps setup completed idempotently.'
    };
  });
}

function initDataSheetHeaders_(sheet, headers) {
  if (!sheet) return;
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else {
    var firstCell = sheet.getRange(1, 1).getValue();
    if (!firstCell) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else {
      // Non-destructively append any newly added trailing headers
      var existingHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
      for (var i = 0; i < headers.length; i++) {
        if (!existingHeaders[i]) {
          sheet.getRange(1, i + 1).setValue(headers[i]);
        }
      }
    }
  }
}

function formatHeaderRow_(sheet, colCount) {
  if (!sheet || !colCount) return;
  try {
    sheet.setFrozenRows(1);
    var headerRange = sheet.getRange(1, 1, 1, colCount);
    headerRange.setBackground(COLORS.HEADER_BG);
    headerRange.setFontColor(COLORS.HEADER_FG);
    headerRange.setFontWeight('bold');
    headerRange.setHorizontalAlignment('left');
    headerRange.setVerticalAlignment('middle');
  } catch (e) {
    // Ignore formatting errors in minimal mock environments
  }
}

function applyTaskMasterValidationAndFormat_(sheet) {
  formatHeaderRow_(sheet, HEADERS.TASK_MASTER.length);
  if (typeof SpreadsheetApp === 'undefined' || !SpreadsheetApp.newDataValidation) return;
  try {
    var maxRows = Math.max(sheet.getMaxRows(), 50);
    var recTypeRule = SpreadsheetApp.newDataValidation()
      .requireValueInList([RECURRENCE_TYPE.WORKING_DAILY, RECURRENCE_TYPE.INTERVAL_DAYS], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, 5, maxRows - 1, 1).setDataValidation(recTypeRule);

    var recModeRule = SpreadsheetApp.newDataValidation()
      .requireValueInList([RECURRENCE_MODE.FIXED_SCHEDULE, RECURRENCE_MODE.COMPLETION_BASED], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, 7, maxRows - 1, 1).setDataValidation(recModeRule);

    var proofRule = SpreadsheetApp.newDataValidation()
      .requireValueInList([PROOF_TYPE.TICKET_ID, PROOF_TYPE.SELF_CONFIRMATION, PROOF_TYPE.EVIDENCE_REQUIRED], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, 8, maxRows - 1, 1).setDataValidation(proofRule);

    sheet.getRange(2, 10, maxRows - 1, 1).setNumberFormat('@');
    sheet.getRange(2, 11, maxRows - 1, 1).insertCheckboxes();

    var initDateRule = SpreadsheetApp.newDataValidation()
      .requireDate()
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, 15, maxRows - 1, 1).setDataValidation(initDateRule);
    sheet.getRange(2, 15, maxRows - 1, 1).setNumberFormat('yyyy-mm-dd');
  } catch (e) {
    // Ignore in mock environment
  }
}

function applyTaskCyclesConditionalFormatting_(sheet) {
  if (typeof SpreadsheetApp === 'undefined' || !SpreadsheetApp.newConditionalFormatRule) return;
  try {
    var range = sheet.getRange('I2:I1000');
    var rules = [
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(CYCLE_STATUS.PENDING)
        .setBackground(COLORS.PENDING_BG)
        .setFontColor(COLORS.PENDING_FG)
        .setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(CYCLE_STATUS.OVERDUE)
        .setBackground(COLORS.OVERDUE_BG)
        .setFontColor(COLORS.OVERDUE_FG)
        .setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(CYCLE_STATUS.COMPLETED)
        .setBackground(COLORS.COMPLETED_BG)
        .setFontColor(COLORS.COMPLETED_FG)
        .setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(CYCLE_STATUS.EVIDENCE_SUBMITTED)
        .setBackground(COLORS.EVIDENCE_SUBMITTED_BG)
        .setFontColor(COLORS.EVIDENCE_SUBMITTED_FG)
        .setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(CYCLE_STATUS.EVIDENCE_VERIFIED)
        .setBackground(COLORS.COMPLETED_BG)
        .setFontColor(COLORS.COMPLETED_FG)
        .setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(CYCLE_STATUS.EVIDENCE_REJECTED)
        .setBackground(COLORS.EVIDENCE_REJECTED_BG)
        .setFontColor(COLORS.EVIDENCE_REJECTED_FG)
        .setRanges([range]).build()
    ];
    sheet.setConditionalFormatRules(rules);
  } catch (e) {
    // Ignore in mock environment
  }
}

/**
 * Resolves or creates the dedicated AlloOps_Evidence folder using the narrow drive.file scope.
 * Prefers Advanced Drive API v3 (Drive.Files) and avoids DriveApp.getFoldersByName (which requires full drive scope).
 */
function ensureEvidenceFolder_(ss, config) {
  var folderName = 'AlloOps_Evidence';

  if (typeof Drive !== 'undefined' && Drive.Files) {
    if (config && config.EVIDENCE_FOLDER_ID) {
      try {
        var existing = Drive.Files.get(config.EVIDENCE_FOLDER_ID, { fields: 'id, name, trashed' });
        if (existing && existing.id && !existing.trashed) {
          return { id: existing.id, name: existing.name, getId: function () { return existing.id; } };
        }
      } catch (e) {
        // Fall through to query/create
      }
    }

    var listRes = Drive.Files.list({
      q: "name = '" + folderName + "' and mimeType = 'application/vnd.google-apps.folder' and trashed = false",
      fields: 'files(id, name)',
      pageSize: 1
    });
    if (listRes && listRes.files && listRes.files.length > 0) {
      var found = listRes.files[0];
      return { id: found.id, name: found.name, getId: function () { return found.id; } };
    }

    var created = Drive.Files.create(
      { name: folderName, mimeType: 'application/vnd.google-apps.folder' },
      null,
      { fields: 'id, name' }
    );
    return { id: created.id, name: created.name, getId: function () { return created.id; } };
  }

  if (typeof DriveApp === 'undefined') return null;
  if (config && config.EVIDENCE_FOLDER_ID) {
    try {
      return DriveApp.getFolderById(config.EVIDENCE_FOLDER_ID);
    } catch (e) {
      // Fall through to create
    }
  }
  return DriveApp.createFolder(folderName);
}

function applySystemProtections_(ss) {
  var protectedNames = [
    SHEETS.TASK_MASTER,
    SHEETS.TASK_CYCLES,
    SHEETS.NOTIFICATION_LOG,
    SHEETS.AUDIT_LOG,
    SHEETS.CONFIGURATION,
    SHEETS.MANAGER_DASHBOARD
  ];
  protectedNames.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh || typeof sh.getProtections !== 'function') return;
    try {
      var existing = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
      if (existing && existing.length > 0) return;
      var prot = sh.protect().setDescription('AlloOps System-Managed Sheet');
      prot.setWarningOnly(true);
    } catch (e) {
      // Ignore in mock or restricted environments
    }
  });
}

/**
 * Authorized, non-destructive action to append missing DEFAULT_CONFIG keys
 * and apply TRUE/FALSE dropdown validation without overwriting existing data.
 */
function migrateMissingConfig() {
  return withScriptLock(function () {
    var ss = getSpreadsheet();
    var config = loadConfig(ss);
    var actor = getCurrentActorEmail();
    if (typeof assertManagerAuthorized_ === 'function') {
      assertManagerAuthorized_(ss, 'CONFIG_MIGRATION', actor, config);
    }
    var res = migrateMissingConfigInternal_(ss, actor);
    if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
    if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);
    return res;
  });
}

function migrateMissingConfigInternal_(ss, actor) {
  var configSheet = ss.getSheetByName(SHEETS.CONFIGURATION);
  if (!configSheet) {
    throw new Error('Configuration sheet not found. Run setupSystem() first.');
  }

  var existingConfig = {};
  var cfgValues = configSheet.getDataRange().getValues();
  for (var i = 1; i < cfgValues.length; i++) {
    var key = String(cfgValues[i][0] || '').trim();
    if (key) existingConfig[key] = true;
  }

  var addedKeys = [];
  DEFAULT_CONFIG.forEach(function (row) {
    if (!existingConfig[row[0]]) {
      configSheet.appendRow(row);
      addedKeys.push(row[0]);
    }
  });

  applyConfigurationValidation_(configSheet);

  if (addedKeys.length > 0) {
    appendAuditLog(
      ss,
      actor || getCurrentActorEmail(),
      'CONFIG_MIGRATED',
      'CONFIGURATION',
      'DEFAULT_CONFIG',
      { addedKeys: addedKeys },
      false
    );
  }

  return {
    ok: true,
    addedKeys: addedKeys,
    message: addedKeys.length > 0
      ? ('Added missing configuration key(s): ' + addedKeys.join(', '))
      : 'All configuration keys are already present.'
  };
}

function applyConfigurationValidation_(configSheet) {
  if (typeof SpreadsheetApp === 'undefined' || !SpreadsheetApp.newDataValidation) return;
  try {
    var boolKeys = {
      REQUIRE_EVIDENCE_ON_OVERDUE: true,
      DRY_RUN_MODE: true,
      DEMO_MODE: true,
      ALLOW_UNAUTHENTICATED_EDIT_FALLBACK: true
    };
    var boolRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['TRUE', 'FALSE'], true)
      .setAllowInvalid(false)
      .build();
    var values = configSheet.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) {
      var k = String(values[i][0] || '').trim();
      if (boolKeys[k]) {
        configSheet.getRange(i + 1, 2).setNumberFormat('@');
        configSheet.getRange(i + 1, 2).setDataValidation(boolRule);
      }
    }
  } catch (e) {
    // Ignore in minimal mock environments
  }
}

if (typeof module !== 'undefined') {
  module.exports = {
    setupSystem: setupSystem,
    migrateMissingConfig: migrateMissingConfig,
    migrateMissingConfigInternal_: migrateMissingConfigInternal_,
    ensureEvidenceFolder_: ensureEvidenceFolder_
  };
}
