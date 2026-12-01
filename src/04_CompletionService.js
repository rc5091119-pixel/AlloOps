/**
 * AlloOps — Completion Service, Validation, Role Authorization, & Evidence Upload
 */

function assertEmployeeAuthorized_(ss, cycle, actorEmail, config) {
  if (!actorEmail || actorEmail === 'system/anonymous') {
    if (String(config.ALLOW_UNAUTHENTICATED_EDIT_FALLBACK).toUpperCase() === 'TRUE') {
      return;
    }
    appendAuditLog(ss, 'unknown', 'UNAUTHORIZED_COMPLETION_ATTEMPT', 'CYCLE', cycle.Cycle_ID, { reason: 'Session identity unavailable' }, String(cycle.Is_Demo).toUpperCase() === 'TRUE', config);
    throw new Error('User identity unavailable from Google Session. Sign in with an authorized Google account, or enable ALLOW_UNAUTHENTICATED_EDIT_FALLBACK=TRUE in Configuration only for local/consumer-Gmail demo testing.');
  }

  var expected = String(cycle.Employee_Email || '').trim().toLowerCase();
  if (!expected || !isValidEmail(expected)) {
    appendAuditLog(
      ss,
      actorEmail,
      'INVALID_CYCLE_ASSIGNMENT',
      'CYCLE',
      cycle.Cycle_ID,
      { employeeEmail: cycle.Employee_Email || '', assignedTo: cycle.Assigned_To || '' },
      String(cycle.Is_Demo).toUpperCase() === 'TRUE',
      config
    );
    throw new Error('Cycle ' + cycle.Cycle_ID + ' has a missing or invalid assigned Employee_Email. Contact Manager to repair assignment.');
  }
  var actual = String(actorEmail).trim().toLowerCase();
  if (actual !== expected) {
    appendAuditLog(
      ss,
      actorEmail,
      'UNAUTHORIZED_COMPLETION_ATTEMPT',
      'CYCLE',
      cycle.Cycle_ID,
      { expectedEmployee: expected, actualActor: actual },
      String(cycle.Is_Demo).toUpperCase() === 'TRUE',
      config
    );
    throw new Error('Unauthorized: Only ' + cycle.Assigned_To + ' (' + cycle.Employee_Email + ') may complete this task.');
  }
}

function assertManagerAuthorized_(ss, targetId, actorEmail, config) {
  if (!actorEmail || actorEmail === 'system/anonymous') {
    if (String(config.ALLOW_UNAUTHENTICATED_EDIT_FALLBACK).toUpperCase() === 'TRUE') {
      return;
    }
    appendAuditLog(ss, 'unknown', 'UNAUTHORIZED_MANAGER_ACTION', 'CYCLE', targetId, { reason: 'Session identity unavailable' }, false, config);
    throw new Error('User identity unavailable from Google Session. Sign in with an authorized Manager/Leadership account, or enable ALLOW_UNAUTHENTICATED_EDIT_FALLBACK=TRUE in Configuration only for local/consumer-Gmail demo testing.');
  }

  var allowed = [];
  if (config.MANAGER_EMAIL) allowed.push(String(config.MANAGER_EMAIL).trim().toLowerCase());
  parseEmailList(config.LEADERSHIP_EMAILS).forEach(function (e) {
    allowed.push(e.toLowerCase());
  });

  var actual = String(actorEmail).trim().toLowerCase();
  if (allowed.length > 0 && allowed.indexOf(actual) === -1) {
    appendAuditLog(
      ss,
      actorEmail,
      'UNAUTHORIZED_MANAGER_ACTION',
      'CYCLE',
      targetId,
      { actualActor: actual, allowedManagers: allowed },
      false,
      config
    );
    throw new Error('Unauthorized: Only the configured Manager or Leadership may perform this action.');
  }
}

function findCycleById_(tcSheet, cycleId) {
  var cycles = readSheetObjects(tcSheet);
  for (var i = 0; i < cycles.length; i++) {
    if (String(cycles[i].Cycle_ID).trim() === String(cycleId).trim()) {
      return cycles[i];
    }
  }
  return null;
}

function findTaskById_(tmSheet, taskId) {
  var tasks = readSheetObjects(tmSheet);
  for (var i = 0; i < tasks.length; i++) {
    if (String(tasks[i].Task_ID).trim() === String(taskId).trim()) {
      return tasks[i];
    }
  }
  return null;
}

/**
 * Enforces backend actionability: rejects completion attempts for UPCOMING cycles
 * (before Available_From). Preserves early completion within the action window.
 */
function assertCycleActionableNow_(ss, cycle, config, actor) {
  var status = String(cycle.Status || '').trim();
  if (status !== CYCLE_STATUS.PENDING) return;
  var now = getNow(config);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var prevCycle = tcSheet ? (buildPrevCycleMap(readSheetObjects(tcSheet))[cycle.Cycle_ID] || null) : null;
  var cls = classifyCycleForDashboard(cycle, now, prevCycle);
  if (cls === 'UPCOMING') {
    var availFrom = normalizeDateString(cycle.Available_From) || normalizeDateString(cycle.Due_Date);
    var winStartMs = getCycleActionWindowStartMs(cycle, prevCycle);
    var availFromDisplay = winStartMs ? formatTimestampIST(new Date(winStartMs)) : availFrom;
    appendAuditLog(
      ss,
      actor,
      'UPCOMING_COMPLETION_BLOCKED',
      'CYCLE',
      cycle.Cycle_ID,
      { availableFrom: availFrom, availableFromTimestamp: availFromDisplay, dueDate: normalizeDateString(cycle.Due_Date) },
      String(cycle.Is_Demo).toUpperCase() === 'TRUE',
      config
    );
    throw new Error('Cycle ' + cycle.Cycle_ID + ' is UPCOMING and not actionable until ' + availFromDisplay + '.');
  }
}

/**
 * Public sidebar/UI entry point: derives identity from Google Session and active spreadsheet.
 */
function submitTicketCompletion(cycleId, ticketId) {
  return withScriptLock(function () {
    return submitTicketCompletionInternal_(cycleId, ticketId, getCurrentActorEmail(), getSpreadsheet());
  });
}

function submitTicketCompletionInternal_(cycleId, ticketId, actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
  var cycle = findCycleById_(tcSheet, cycleId);
  if (!cycle) throw new Error('Cycle not found: ' + cycleId);

  var actor = actorOverride || getCurrentActorEmail();
  var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
  assertEmployeeAuthorized_(ss, cycle, actor, config);
  assertCycleActionableNow_(ss, cycle, config, actor);

  if (!isCycleOpenForEmployee(cycle.Status)) {
    appendAuditLog(ss, actor, 'DUPLICATE_COMPLETION_BLOCKED', 'CYCLE', cycleId, { status: cycle.Status }, isDemo, config);
    throw new Error('Cycle ' + cycleId + ' is already ' + cycle.Status + '. Duplicate completion is blocked.');
  }

  var nowTkt = getNow(config);
  var policyTkt = resolveEffectiveProofRequirement(cycle, config, nowTkt);
  if (!policyTkt.requiresTicketId) {
    throw new Error('Cycle ' + cycleId + ' does not accept Ticket ID completion (Proof_Type: ' + policyTkt.effectiveProofType + ').');
  }
  if (policyTkt.requiresEvidence) {
    if (policyTkt.needsPersistUpgrade && typeof upgradeCycleToOverdueEvidenceIfNeeded_ === 'function') {
      upgradeCycleToOverdueEvidenceIfNeeded_(ss, tcSheet, cycle, config, 'SYSTEM_POLICY', nowTkt, false);
      if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
      if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);
    }
    var reqTktCode = cycle.Verification_Code || generateVerificationCode(cycle.Cycle_ID);
    appendAuditLog(
      ss,
      actor,
      'OVERDUE_TICKET_ONLY_REJECTED',
      'CYCLE',
      cycleId,
      { effectiveProofType: policyTkt.effectiveProofType, verificationCode: reqTktCode },
      isDemo,
      config
    );
    throw new Error(
      'Overdue portal task requires BOTH a valid Ticket ID and screenshot evidence with verification code ' + reqTktCode + '. Submit both in the Employee Action Sidebar.'
    );
  }

  var cleanTicket = String(ticketId || '').trim();
  var task = findTaskById_(tmSheet, cycle.Task_ID);
  var regexStr = (task && task.Ticket_Regex) ? String(task.Ticket_Regex).trim() : (config.DEFAULT_TICKET_REGEX || '^[A-Z0-9-]{4,32}$');
  var re = new RegExp(regexStr);
  if (!cleanTicket || !re.test(cleanTicket)) {
    appendAuditLog(ss, actor, 'INVALID_TICKET_REJECTED', 'CYCLE', cycleId, { ticketId: cleanTicket, pattern: regexStr }, isDemo, config);
    throw new Error('Invalid Ticket ID "' + cleanTicket + '". Must match pattern: ' + regexStr);
  }

  var nowStr = formatTimestampIST(getNow(config));
  cycle.Ticket_ID = cleanTicket;
  cycle.Completion_Method = 'TICKET_ID';
  cycle.Status = CYCLE_STATUS.COMPLETED;
  cycle.Completed_At = nowStr;
  cycle.Completed_By = actor;
  cycle.Updated_At = nowStr;

  writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);

  appendAuditLog(
    ss,
    actor,
    'TASK_COMPLETED_TICKET',
    'CYCLE',
    cycleId,
    { ticketId: cleanTicket, taskId: cycle.Task_ID },
    isDemo,
    config
  );

  ensureNextCycleForTask_(ss, cycle.Task_ID, cycle, config);
  if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
  if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return { ok: true, cycleId: cycleId, status: cycle.Status, ticketId: cleanTicket };
}

/**
 * Public sidebar/UI entry point: records daily self-confirmation for the authenticated user.
 */
function submitDailySelfConfirmation(cycleId) {
  return withScriptLock(function () {
    return submitDailySelfConfirmationInternal_(cycleId, getCurrentActorEmail(), getSpreadsheet());
  });
}

function submitDailySelfConfirmationInternal_(cycleId, actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var cycle = findCycleById_(tcSheet, cycleId);
  if (!cycle) throw new Error('Cycle not found: ' + cycleId);

  var actor = actorOverride || getCurrentActorEmail();
  var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
  assertEmployeeAuthorized_(ss, cycle, actor, config);
  assertCycleActionableNow_(ss, cycle, config, actor);

  if (!isCycleOpenForEmployee(cycle.Status)) {
    appendAuditLog(ss, actor, 'DUPLICATE_COMPLETION_BLOCKED', 'CYCLE', cycleId, { status: cycle.Status }, isDemo, config);
    throw new Error('Cycle ' + cycleId + ' is already ' + cycle.Status + '. Duplicate completion is blocked.');
  }

  var now = getNow(config);
  var policy = resolveEffectiveProofRequirement(cycle, config, now);
  if (policy.effectiveProofType !== PROOF_TYPE.SELF_CONFIRMATION) {
    if (policy.needsPersistUpgrade && typeof upgradeCycleToOverdueEvidenceIfNeeded_ === 'function') {
      upgradeCycleToOverdueEvidenceIfNeeded_(ss, tcSheet, cycle, config, 'SYSTEM_POLICY', now, false);
      if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
      if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);
    }
    var reqCode = cycle.Verification_Code || generateVerificationCode(cycle.Cycle_ID);
    appendAuditLog(
      ss,
      actor,
      'OVERDUE_SELF_CONFIRMATION_REJECTED',
      'CYCLE',
      cycleId,
      { effectiveProofType: policy.effectiveProofType, verificationCode: reqCode },
      isDemo,
      config
    );
    throw new Error(
      'Overdue task requires screenshot evidence (' + policy.effectiveProofType + ') with verification code ' + reqCode + '; self-confirmation is disabled.'
    );
  }

  var nowStr = formatTimestampIST(getNow(config));
  cycle.Completion_Method = 'SELF_CONFIRMATION';
  cycle.Status = CYCLE_STATUS.COMPLETED;
  cycle.Completed_At = nowStr;
  cycle.Completed_By = actor;
  cycle.Updated_At = nowStr;

  writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);

  appendAuditLog(
    ss,
    actor,
    'TASK_COMPLETED_SELF_CONFIRM',
    'CYCLE',
    cycleId,
    { taskId: cycle.Task_ID },
    isDemo,
    config
  );

  ensureNextCycleForTask_(ss, cycle.Task_ID, cycle, config);
  if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
  if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return { ok: true, cycleId: cycleId, status: cycle.Status };
}

/**
 * Public sidebar/UI entry point: uploads screenshot evidence to Google Drive.
 */
function submitEvidenceCompletion(payload) {
  return withScriptLock(function () {
    return submitEvidenceCompletionInternal_(payload, getCurrentActorEmail(), getSpreadsheet());
  });
}

function submitEvidenceCompletionInternal_(payload, actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var cycleId = payload && payload.cycleId;
  var cycle = findCycleById_(tcSheet, cycleId);
  if (!cycle) throw new Error('Cycle not found: ' + cycleId);

  var actor = actorOverride || getCurrentActorEmail();
  var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
  assertEmployeeAuthorized_(ss, cycle, actor, config);
  assertCycleActionableNow_(ss, cycle, config, actor);

  if (!isCycleOpenForEmployee(cycle.Status)) {
    appendAuditLog(ss, actor, 'DUPLICATE_COMPLETION_BLOCKED', 'CYCLE', cycleId, { status: cycle.Status }, isDemo, config);
    throw new Error('Cycle ' + cycleId + ' is already ' + cycle.Status + '. Duplicate submission is blocked.');
  }

  var nowEv = getNow(config);
  var policyEv = resolveEffectiveProofRequirement(cycle, config, nowEv);
  if (!policyEv.requiresEvidence) {
    throw new Error('Cycle ' + cycleId + ' does not use evidence upload (Proof_Type: ' + policyEv.effectiveProofType + ').');
  }

  var validatedTicketId = '';
  if (policyEv.requiresTicketId) {
    var tmSheet = ss.getSheetByName(SHEETS.TASK_MASTER);
    var task = findTaskById_(tmSheet, cycle.Task_ID);
    var regexStr = (task && task.Ticket_Regex) ? String(task.Ticket_Regex).trim() : (config.DEFAULT_TICKET_REGEX || '^[A-Z0-9-]{4,32}$');
    var re = new RegExp(regexStr);
    validatedTicketId = String((payload && payload.ticketId) || cycle.Ticket_ID || '').trim();
    if (!validatedTicketId || !re.test(validatedTicketId)) {
      appendAuditLog(ss, actor, 'INVALID_TICKET_REJECTED', 'CYCLE', cycleId, { ticketId: validatedTicketId, pattern: regexStr }, isDemo, config);
      throw new Error('Invalid Ticket ID "' + validatedTicketId + '". Must match pattern: ' + regexStr);
    }
  }

  if (policyEv.needsPersistUpgrade && typeof upgradeCycleToOverdueEvidenceIfNeeded_ === 'function') {
    upgradeCycleToOverdueEvidenceIfNeeded_(ss, tcSheet, cycle, config, 'SYSTEM_POLICY', nowEv, true);
  }

  var allowedTypes = ['image/png', 'image/jpeg', 'image/jpg', 'image/webp', 'application/pdf'];
  var mimeType = String((payload && payload.mimeType) || '').toLowerCase().trim();
  if (allowedTypes.indexOf(mimeType) === -1) {
    throw new Error('Unsupported evidence file type: ' + mimeType + '. Allowed: PNG, JPEG, WEBP, PDF.');
  }

  var base64Data = String((payload && payload.base64Data) || '').trim();
  if (!base64Data) {
    throw new Error('Evidence file content cannot be empty.');
  }
  if (base64Data.length > 14 * 1024 * 1024) {
    throw new Error('Evidence file exceeds maximum 10 MB limit.');
  }

  var fileName = String((payload && payload.fileName) || (cycleId + '_evidence.png')).replace(/[^a-zA-Z0-9._-]/g, '_');
  var storedName = cycleId + '_' + fileName;

  var fileId = '';
  var fileUrl = '';
  var sharingWarning = '';

  if (typeof Utilities === 'undefined') {
    throw new Error('Utilities service is unavailable in this environment.');
  }

  var bytes = Utilities.base64Decode(base64Data);
  if (bytes.length > 10 * 1024 * 1024) {
    throw new Error('Decoded evidence file exceeds maximum 10 MB limit.');
  }
  var blob = Utilities.newBlob(bytes, mimeType, storedName);

  var folder = ensureEvidenceFolder_(ss, config);
  var folderId = folder ? folder.getId() : '';
  if (folderId && !config.EVIDENCE_FOLDER_ID) {
    setConfigValue(ss, 'EVIDENCE_FOLDER_ID', folderId);
    config.EVIDENCE_FOLDER_ID = folderId;
  }

  if (typeof Drive !== 'undefined' && Drive.Files) {
    var resource = { name: storedName };
    if (folderId) resource.parents = [folderId];
    var created = Drive.Files.create(resource, blob, { fields: 'id, webViewLink' });
    fileId = created.id;
    fileUrl = created.webViewLink || ('https://drive.google.com/file/d/' + fileId + '/view');

    if (isValidEmail(config.MANAGER_EMAIL)) {
      try {
        Drive.Permissions.create(
          { role: 'reader', type: 'user', emailAddress: config.MANAGER_EMAIL },
          fileId,
          { sendNotificationEmail: false }
        );
      } catch (shareErr) {
        sharingWarning = 'Could not grant manager viewer access to ' + config.MANAGER_EMAIL + ': ' + (shareErr.message || shareErr);
        appendAuditLog(
          ss,
          actor,
          'EVIDENCE_SHARING_WARNING',
          'CYCLE',
          cycleId,
          { managerEmail: config.MANAGER_EMAIL, error: sharingWarning },
          isDemo,
          config
        );
      }
    }
  } else if (typeof DriveApp !== 'undefined') {
    var file = folder ? folder.createFile(blob) : DriveApp.createFile(blob);
    // Restrict sharing: never public; share view access only with configured manager
    try {
      file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
    } catch (privErr) {
      sharingWarning = 'Could not enforce PRIVATE sharing: ' + (privErr.message || privErr);
    }
    if (isValidEmail(config.MANAGER_EMAIL)) {
      try {
        file.addViewer(config.MANAGER_EMAIL);
      } catch (shareErr) {
        sharingWarning = 'Could not grant manager viewer access to ' + config.MANAGER_EMAIL + ': ' + (shareErr.message || shareErr);
        appendAuditLog(
          ss,
          actor,
          'EVIDENCE_SHARING_WARNING',
          'CYCLE',
          cycleId,
          { managerEmail: config.MANAGER_EMAIL, error: sharingWarning },
          isDemo,
          config
        );
      }
    }
    fileId = file.getId();
    fileUrl = file.getUrl();
  } else {
    throw new Error('Drive service is unavailable in this environment.');
  }

  var nowStr = formatTimestampIST(getNow(config));
  if (validatedTicketId) {
    cycle.Ticket_ID = validatedTicketId;
  }
  cycle.Evidence_File_ID = fileId;
  cycle.Evidence_URL = fileUrl;
  cycle.Evidence_Review_Status = EVIDENCE_REVIEW_STATUS.PENDING_REVIEW;
  cycle.Completion_Method = policyEv.requiresTicketId ? 'TICKET_AND_EVIDENCE' : 'EVIDENCE_UPLOAD';
  cycle.Status = CYCLE_STATUS.EVIDENCE_SUBMITTED;
  cycle.Completed_At = nowStr;
  cycle.Completed_By = actor;
  cycle.Updated_At = nowStr;

  writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);

  appendAuditLog(
    ss,
    actor,
    'EVIDENCE_SUBMITTED',
    'CYCLE',
    cycleId,
    {
      fileId: fileId,
      verificationCode: cycle.Verification_Code,
      fileName: storedName,
      ticketId: validatedTicketId || undefined,
      completionMethod: cycle.Completion_Method,
      sharingWarning: sharingWarning || undefined
    },
    isDemo,
    config
  );

  ensureNextCycleForTask_(ss, cycle.Task_ID, cycle, config);
  if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
  if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return {
    ok: true,
    cycleId: cycleId,
    status: cycle.Status,
    evidenceFileId: fileId,
    evidenceUrl: fileUrl,
    sharingWarning: sharingWarning || ''
  };
}

/**
 * Public sidebar/UI entry point: allows authenticated Manager/Leadership to approve or reject evidence.
 */
function reviewEvidence(cycleId, decision, notes) {
  return withScriptLock(function () {
    return reviewEvidenceInternal_(cycleId, decision, notes, getCurrentActorEmail(), getSpreadsheet());
  });
}

function reviewEvidenceInternal_(cycleId, decision, notes, actorOverride, ssOverride) {
  var ss = getSpreadsheet(ssOverride);
  var config = loadConfig(ss);
  var tcSheet = ss.getSheetByName(SHEETS.TASK_CYCLES);
  var cycle = findCycleById_(tcSheet, cycleId);
  if (!cycle) throw new Error('Cycle not found: ' + cycleId);

  var actor = actorOverride || getCurrentActorEmail();
  var isDemo = String(cycle.Is_Demo).toUpperCase() === 'TRUE';
  assertManagerAuthorized_(ss, cycleId, actor, config);

  if (cycle.Status !== CYCLE_STATUS.EVIDENCE_SUBMITTED) {
    throw new Error('Cycle ' + cycleId + ' is not awaiting evidence review (Current status: ' + cycle.Status + ').');
  }

  var cleanDecision = String(decision || '').trim().toUpperCase();
  var cleanNotes = String(notes || '').trim();
  var nowStr = formatTimestampIST(getNow(config));

  if (cleanDecision === 'APPROVE' || cleanDecision === 'APPROVED') {
    cycle.Evidence_Review_Status = EVIDENCE_REVIEW_STATUS.APPROVED;
    cycle.Status = CYCLE_STATUS.EVIDENCE_VERIFIED;
    cycle.Completed_At = nowStr;
  } else if (cleanDecision === 'REJECT' || cleanDecision === 'REJECTED') {
    if (!cleanNotes) {
      throw new Error('Rejection notes are required when rejecting evidence.');
    }
    cycle.Evidence_Review_Status = EVIDENCE_REVIEW_STATUS.REJECTED;
    cycle.Status = CYCLE_STATUS.EVIDENCE_REJECTED;
  } else {
    throw new Error('Invalid review decision. Use APPROVE or REJECT.');
  }

  cycle.Evidence_Reviewed_By = actor;
  cycle.Evidence_Reviewed_At = nowStr;
  cycle.Evidence_Review_Notes = cleanNotes;
  cycle.Updated_At = nowStr;

  writeSheetRowByIndex(tcSheet, HEADERS.TASK_CYCLES, cycle._rowIndex, cycle);

  if (cycle.Status === CYCLE_STATUS.EVIDENCE_VERIFIED) {
    ensureNextCycleForTask_(ss, cycle.Task_ID, cycle, config);
  }

  appendAuditLog(
    ss,
    actor,
    cleanDecision === 'APPROVE' || cleanDecision === 'APPROVED' ? 'EVIDENCE_APPROVED' : 'EVIDENCE_REJECTED',
    'CYCLE',
    cycleId,
    { notes: cleanNotes },
    isDemo,
    config
  );

  if (typeof refreshEmployeeDashboard === 'function') refreshEmployeeDashboard(ss);
  if (typeof refreshManagerDashboard === 'function') refreshManagerDashboard(ss);

  return {
    ok: true,
    cycleId: cycleId,
    status: cycle.Status,
    reviewStatus: cycle.Evidence_Review_Status
  };
}

if (typeof module !== 'undefined') {
  module.exports = {
    submitTicketCompletion: submitTicketCompletion,
    submitTicketCompletionInternal_: submitTicketCompletionInternal_,
    submitDailySelfConfirmation: submitDailySelfConfirmation,
    submitDailySelfConfirmationInternal_: submitDailySelfConfirmationInternal_,
    submitEvidenceCompletion: submitEvidenceCompletion,
    submitEvidenceCompletionInternal_: submitEvidenceCompletionInternal_,
    reviewEvidence: reviewEvidence,
    reviewEvidenceInternal_: reviewEvidenceInternal_,
    findCycleById_: findCycleById_,
    findTaskById_: findTaskById_
  };
}
