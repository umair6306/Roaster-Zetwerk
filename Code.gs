
const SS = SpreadsheetApp.getActiveSpreadsheet();
const ALL_SHEET = '@ALL';
const USERS_SHEET = 'Users';
const REQUESTS_SHEET = 'Requests';
const AUDIT_SHEET = 'AuditLog';
const SUPERVISOR_SHEET = 'Supervisor';
const PENDING_UPLOADS_SHEET = 'PendingUploads';

// PendingUploads columns. A-I hold the payload saved by the upload form, column J
// keeps the uploader email and column K stores the Admin rejection remarks.
const PENDING_UPLOAD_COL = {
  BATCH_ID: 1,
  UPLOAD_TIME: 2,
  UPLOADER_NAME: 3,
  BU: 4,
  EMP_CODE: 5,
  EMP_NAME: 6,
  DATE: 7,
  NEW_SHIFT: 8,
  STATUS: 9,
  UPLOADER_EMAIL: 10,
  REJECTION_REMARKS: 11
};

const PENDING_UPLOAD_EMAIL_HEADER = 'Uploader Email';
const PENDING_UPLOAD_REMARKS_HEADER = 'Rejection Remarks';

// Rejection remarks are compulsory and kept short enough for a sheet cell and email.
const UPLOAD_REJECTION_REMARKS_MAX = 1000;

// Client-side stakeholders with hard-coded, read-only access.
// They are intentionally not stored in Users or @ALL.
// Portfolio copy: these are placeholder addresses on the reserved example.com domain.
// Replace them with real stakeholder emails before deploying.
const VIEW_ONLY_EMAILS = [
  'viewer01@example.com',
  'viewer02@example.com',
  'viewer03@example.com',
  'viewer04@example.com',
  'viewer05@example.com',
  'viewer06@example.com',
  'viewer07@example.com',
  'viewer08@example.com',
  'viewer09@example.com'
];

// Final Admin approvers notified after Manager approval.
// Portfolio copy: placeholder addresses on the reserved example.com domain.
const ADMIN_APPROVER_EMAILS = [
  'admin.approver1@example.com',
  'admin.approver2@example.com'
];

// Existing Requests columns A-L are preserved. Workflow metadata is appended M-U.
const REQ_COL = {
  ID: 1,
  TIMESTAMP: 2,
  REQUESTED_BY: 3,
  EMP_CODE: 4,
  EMP_NAME: 5,
  DATE: 6,
  OLD_SHIFT: 7,
  NEW_SHIFT: 8,
  REASON: 9,
  STATUS: 10,
  ACTION_BY: 11,
  ACTION_TIME: 12,
  EMPLOYEE_BU: 13,
  MANAGER_EMAILS: 14,
  MANAGER_STATUS: 15,
  MANAGER_ACTION_BY: 16,
  MANAGER_ACTION_TIME: 17,
  ADMIN_STATUS: 18,
  ADMIN_ACTION_BY: 19,
  ADMIN_ACTION_TIME: 20,
  REQUESTER_EMAIL: 21,
  MANAGER_APPROVAL_TOKEN: 22,
  MANAGER_TOKEN_EXPIRES: 23,
  MANAGER_TOKEN_USED: 24,
  ADMIN_APPROVAL_TOKEN: 25,
  ADMIN_TOKEN_EXPIRES: 26,
  ADMIN_TOKEN_USED: 27,
  GROUP_ID: 28
};

const EMAIL_APPROVAL_TOKEN_HOURS = 168; // 7 days

// Audit Log paging. Raise the default if Admins want more rows per page.
const AUDIT_PAGE_SIZE_DEFAULT = 300;
const AUDIT_PAGE_SIZE_MAX = 2000;

// Requests and Manager Approvals paging. A long request history used to be sent
// in one go, which reached about 1 MB after a few thousand changes.
const REQUEST_PAGE_SIZE_DEFAULT = 200;
const REQUEST_PAGE_SIZE_MAX = 1000;

// Supervisor sheet range: which columns of the "Supervisor" sheet are shown.
// This single setting locks BOTH places that read the Supervisor sheet: the
// Supervisor tab and the supervisor block on the Next Day Roster. Change these
// two numbers to widen or narrow the range, for example 1 and 20 to show
// columns A to T, or 1 and 8 for A to H. Nothing else needs editing.
const SUPERVISOR_SHEET_FIRST_COLUMN = 1;   // A
const SUPERVISOR_SHEET_LAST_COLUMN = 12;   // L

// Roster display window. false shows dates from the 1st of the current month
// through the latest available date in @ALL / Supervisor for every role.
// Set true to limit All Agents and Supervisor views to the current month only.
const ROSTER_CURRENT_MONTH_ONLY = false;

const APP_SYNC_PROPERTY = 'ROASTER_APP_SYNC_STATE_V1';
const AUTO_REFRESH_WATCHED_SHEETS = [
  ALL_SHEET,
  USERS_SHEET,
  REQUESTS_SHEET,
  AUDIT_SHEET,
  SUPERVISOR_SHEET,
  PENDING_UPLOADS_SHEET
];

// ============ SOFT AUTO-REFRESH / CHANGE FEED ============
// Apps Script web apps cannot push directly to an open browser. The client therefore
// checks this small change token periodically and refreshes only the active section.
function getAppSyncState() {
  verifyAutoRefreshAccess_();
  return readAppSyncState_();
}

// Avoid reading the entire Users sheet on every 10-second browser check. Access is
// cached per signed-in user for five minutes; all real data calls still use verifyUser().
function verifyAutoRefreshAccess_() {
  const email = Session.getActiveUser().getEmail();
  if (!email) {
    throw new Error('Unable to detect your Google account. Please sign in again.');
  }

  const cache = CacheService.getUserCache();
  const cacheKey = 'auto-refresh-access:' + email.toLowerCase().trim();
  if (cache.get(cacheKey) === 'allowed') return;

  const result = getCurrentUser();
  if (!result.success) throw new Error(result.message);
  cache.put(cacheKey, 'allowed', 300);
}

function readAppSyncState_() {
  const raw = PropertiesService.getScriptProperties().getProperty(APP_SYNC_PROPERTY);
  if (!raw) {
    return {
      token: '0',
      changedAt: 0,
      source: 'initial',
      scopes: ['all']
    };
  }

  try {
    const state = JSON.parse(raw);
    if (state && state.token) return state;
  } catch (err) {
    // A malformed/old property must never stop the web app from loading.
  }

  return {
    token: '0',
    changedAt: 0,
    source: 'initial',
    scopes: ['all']
  };
}

function publishAppEvent_(source, scopes, skipFlush) {
  if (!skipFlush) SpreadsheetApp.flush();

  const state = {
    token: new Date().getTime() + '-' + Utilities.getUuid(),
    changedAt: new Date().getTime(),
    source: source || 'data-change',
    scopes: scopes && scopes.length ? scopes : ['all']
  };

  PropertiesService.getScriptProperties()
    .setProperty(APP_SYNC_PROPERTY, JSON.stringify(state));

  return state;
}

function withAppEvent_(result, source, scopes) {
  if (result && result.success) {
    result.syncState = publishAppEvent_(source, scopes, false);
  }
  return result;
}

function getSyncScopesForSheet_(sheetName) {
  switch (sheetName) {
    case ALL_SHEET:
      return ['agents', 'roster', 'upload'];
    case USERS_SHEET:
      return ['auth'];
    case REQUESTS_SHEET:
      return ['requests'];
    case AUDIT_SHEET:
      return ['audit'];
    case SUPERVISOR_SHEET:
      return ['roster'];
    case PENDING_UPLOADS_SHEET:
      return ['uploads'];
    default:
      return ['all'];
  }
}

// Fires automatically for normal cell edits when this project is bound to the roster
// spreadsheet. Script/API writes do not fire onEdit, so every server mutation below
// also publishes its own event explicitly.
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheetName = e.range.getSheet().getName();
    if (AUTO_REFRESH_WATCHED_SHEETS.indexOf(sheetName) === -1) return;

    publishAppEvent_(
      'spreadsheet-edit:' + sheetName,
      getSyncScopesForSheet_(sheetName),
      true
    );
  } catch (err) {
    console.error('Auto-refresh onEdit error: ' + err.message);
  }
}

// Install this once if you also want row/column inserts, imports, sheet creation, etc.
// to notify open web-app sessions. Normal web-app actions work without this trigger.
function handleRosterSpreadsheetChange(e) {
  try {
    publishAppEvent_(
      'spreadsheet-change:' + ((e && e.changeType) || 'OTHER'),
      ['all'],
      true
    );
  } catch (err) {
    console.error('Auto-refresh change-trigger error: ' + err.message);
  }
}

function installAutoRefreshTrigger() {
  verifyUser('Admin');

  const handler = 'handleRosterSpreadsheetChange';
  const alreadyInstalled = ScriptApp.getProjectTriggers().some(function (trigger) {
    return trigger.getHandlerFunction() === handler &&
      trigger.getTriggerSourceId() === SS.getId();
  });

  if (!alreadyInstalled) {
    ScriptApp.newTrigger(handler)
      .forSpreadsheet(SS)
      .onChange()
      .create();
  }

  const result = {
    success: true,
    installed: !alreadyInstalled,
    message: alreadyInstalled
      ? 'Auto-refresh spreadsheet trigger is already installed.'
      : 'Auto-refresh spreadsheet trigger installed.'
  };

  result.syncState = publishAppEvent_('trigger-installed', ['all'], true);
  return result;
}

// ============ ENTRY POINT ============
function doGet(e) {
  const approvalToken = e && e.parameter
    ? (e.parameter.approvalToken || '').toString().trim()
    : '';

  if (approvalToken) {
    return HtmlService.createHtmlOutput(buildEmailApprovalPage_(approvalToken))
      .setTitle('Roaster Request Approval')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Roaster Zetwerk')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function buildEmailApprovalPage_(token) {
  const safeToken = JSON.stringify(token);
  const toolUrl = getWebAppUrl_();
  const safeToolUrl = escapeHtml_(toolUrl || '#');

  return '<!DOCTYPE html><html><head><base target="_top">' +
    '<meta name="viewport" content="width=device-width,initial-scale=1">' +
    '<style>' +
    'body{margin:0;background:#f4f6f9;color:#172033;font-family:Arial,sans-serif;}' +
    '.wrap{max-width:680px;margin:40px auto;padding:16px;}' +
    '.card{background:#fff;border:1px solid #e5e7eb;border-radius:12px;padding:24px;' +
    'box-shadow:0 8px 24px rgba(23,32,51,.08);}' +
    'h1{font-size:22px;margin:0 0 8px;}p{line-height:1.5;color:#4b5563;}' +
    '.details{margin:18px 0;padding:14px;background:#f8fafc;border-radius:8px;line-height:1.7;}' +
    '.btn{border:0;border-radius:7px;padding:10px 16px;font-weight:700;cursor:pointer;' +
    'background:#2563eb;color:#fff;margin-right:8px;}' +
    '.btn:disabled{opacity:.5;cursor:not-allowed;}.link{color:#2563eb;text-decoration:none;}' +
    '.ok{color:#047857;font-weight:700}.error{color:#b91c1c;font-weight:700}' +
    '</style></head><body><div class="wrap"><div class="card">' +
    '<h1>Shift Request Approval</h1>' +
    '<p id="message">Checking the request and your access...</p>' +
    '<div id="details" class="details" style="display:none"></div>' +
    '<button id="approveBtn" class="btn" style="display:none" onclick="approveRequest()">Approve Request</button>' +
    '<a class="link" href="' + safeToolUrl + '">Open Full Tool</a>' +
    '</div></div><script>' +
    'const APPROVAL_TOKEN=' + safeToken + ';' +
    'const msg=document.getElementById("message");' +
    'const details=document.getElementById("details");' +
    'const btn=document.getElementById("approveBtn");' +
    'function fail(err){msg.className="error";msg.textContent=(err&&err.message)||String(err);btn.style.display="none";}' +
    'function load(){google.script.run.withSuccessHandler(function(r){' +
    'if(!r.success){fail(r.message);return;}' +
    'msg.textContent="Review the details below, then approve explicitly.";' +
    'details.style.display="block";' +
    'const changeCount=r.changeCount||1;' +
    'let text="Stage: "+r.stage+" | Request: "+r.requestId+" | Requested by: "+r.requestedBy+' +
    '"+String.fromCharCode(10)+"Total Changes: "+changeCount+" | Agents: "+(r.agentCount||1)+" | Dates: "+(r.dateCount||1)+' +
    '"+String.fromCharCode(10)+"BUs: "+(r.bu||"-");' +
    'if(changeCount===1){text+=" "+String.fromCharCode(10)+"Shift: "+r.oldShift+" -> "+r.newShift+" | Date: "+r.date+" | Reason: "+(r.reason||"-");}' +
    '(r.changes||[]).forEach(function(c){text+=" "+String.fromCharCode(10)+" - "+c.empName+" ("+c.empCode+") "+c.date+" : "+(c.oldShift||"-")+" -> "+c.newShift;});' +
    'details.style.whiteSpace="pre-wrap";details.textContent=text;' +
    'if(r.canApprove){btn.style.display="inline-block";}else{msg.className="error";msg.textContent=r.message||"This request cannot be approved.";}' +
    '}).withFailureHandler(fail).getEmailApprovalDetails(APPROVAL_TOKEN);}' +
    'function approveRequest(){if(!confirm("Approve this shift request? All changes in it will be approved together."))return;btn.disabled=true;msg.textContent="Approving...";' +
    'google.script.run.withSuccessHandler(function(r){if(r.success){msg.className="ok";msg.textContent=r.message;btn.style.display="none";}' +
    'else{fail(r.message);btn.disabled=false;}}).withFailureHandler(function(e){fail(e);btn.disabled=false;}).processEmailApproval(APPROVAL_TOKEN);}' +
    'load();</script></body></html>';
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ============ AUTH: AUTO GOOGLE LOGIN ============
function isHardCodedViewerEmail_(email) {
  const normalizedEmail = normalizeIdentity_(email);
  return VIEW_ONLY_EMAILS.some(function (allowedEmail) {
    return normalizeIdentity_(allowedEmail) === normalizedEmail;
  });
}

function getViewerDisplayName_(email) {
  const localPart = (email || '').toString().split('@')[0];
  if (!localPart) return email;

  return localPart
    .split(/[._-]+/)
    .filter(function (part) { return part; })
    .map(function (part) {
      return part.charAt(0).toUpperCase() + part.slice(1).toLowerCase();
    })
    .join(' ');
}

function parseRolesFromCell_(value) {
  return (value || '')
    .toString()
    .split(/[,|/]+/)
    .map(function (role) { return role.trim(); })
    .filter(function (role) { return role; });
}

function parseBUGroups_(value) {
  return (value || '')
    .toString()
    .split(',')
    .map(function (bu) { return bu.trim(); })
    .filter(function (bu) { return bu; });
}

function uniqueValues_(values) {
  const seen = {};
  return values.filter(function (value) {
    const key = normalizeIdentity_(value);
    if (!key || seen[key]) return false;
    seen[key] = true;
    return true;
  });
}

function getCurrentUser() {
  const signedInEmail = Session.getActiveUser().getEmail();
  if (!signedInEmail) {
    return {
      success: false,
      message: 'Unable to detect your Google account. Please sign in with your Zetwerk email.'
    };
  }

  // Hard-coded viewers are checked before Users. Even if one is accidentally added
  // to Users later, this allowlist keeps that account strictly view-only.
  if (isHardCodedViewerEmail_(signedInEmail)) {
    return {
      success: true,
      user: {
        email: signedInEmail.toLowerCase().trim(),
        role: 'Viewer',
        roles: ['Viewer'],
        name: getViewerDisplayName_(signedInEmail),
        buGroups: [],
        supervisorBuGroups: [],
        managerBuGroups: [],
        empCode: ''
      }
    };
  }

  const sheet = SS.getSheetByName(USERS_SHEET);
  if (!sheet) return { success: false, message: 'Users sheet not found.' };

  const data = getUsersSheetValues_();
  const loginEmail = normalizeIdentity_(signedInEmail);
  const matchingRows = [];

  for (let i = 1; i < data.length; i++) {
    if (normalizeIdentity_(data[i][0]) === loginEmail) matchingRows.push(data[i]);
  }

  if (matchingRows.length === 0) {
    return {
      success: false,
      message:
        'Access Denied: Your email (' + signedInEmail +
        ') is not registered in the Users sheet.'
    };
  }

  const roles = uniqueValues_([].concat.apply([], matchingRows.map(function (row) {
    return parseRolesFromCell_(row[1]);
  })));

  if (roles.length === 0) {
    return { success: false, message: 'No valid role is configured for your account.' };
  }

  // Agent-only identity never depends on Users Name, BU, Supervisor, or BU Groups.
  if (roles.length === 1 && roles[0] === 'Agent') {
    const agentIdentity = resolveAgentIdentityByEmail_(signedInEmail);
    if (!agentIdentity.success) return agentIdentity;

    return {
      success: true,
      user: {
        email: agentIdentity.agent.email,
        role: 'Agent',
        roles: ['Agent'],
        name: agentIdentity.agent.name,
        empCode: agentIdentity.agent.empCode,
        buGroups: [],
        supervisorBuGroups: [],
        managerBuGroups: []
      }
    };
  }

  // Preserve old behaviour using role priority. A user listed with both roles can
  // therefore remain Supervisor while also receiving Manager approval rights from a
  // second Manager row.
  const rolePriority = ['Admin', 'Supervisor', 'Manager', 'Agent'];
  let primaryRole = roles[0];
  for (let p = 0; p < rolePriority.length; p++) {
    if (roles.indexOf(rolePriority[p]) > -1) {
      primaryRole = rolePriority[p];
      break;
    }
  }

  function rowsForRole_(role) {
    return matchingRows.filter(function (row) {
      return parseRolesFromCell_(row[1]).indexOf(role) > -1;
    });
  }

  function groupsForRole_(role) {
    return uniqueValues_([].concat.apply([], rowsForRole_(role).map(function (row) {
      return parseBUGroups_(row[3]);
    })));
  }

  const primaryRows = rowsForRole_(primaryRole);
  const identityRow = primaryRows.length > 0 ? primaryRows[0] : matchingRows[0];
  const supervisorBuGroups = groupsForRole_('Supervisor');
  const managerBuGroups = groupsForRole_('Manager');
  let buGroups = parseBUGroups_(identityRow[3]);
  if (primaryRole === 'Supervisor') buGroups = supervisorBuGroups;
  if (primaryRole === 'Manager') buGroups = managerBuGroups;

  return {
    success: true,
    user: {
      email: signedInEmail.toLowerCase().trim(),
      role: primaryRole,
      roles: roles,
      name: (identityRow[2] || '').toString().trim() || getViewerDisplayName_(signedInEmail),
      buGroups: buGroups,
      supervisorBuGroups: supervisorBuGroups,
      managerBuGroups: managerBuGroups,
      empCode: (identityRow[4] || '').toString().trim()
    }
  };
}

// Resolve exactly one active @ALL employee using only the signed-in Google email.
// No name, supervisor, or BU matching is used for Agent authorization.
function resolveAgentIdentityByEmail_(signedInEmail) {
  const allSheet = SS.getSheetByName(ALL_SHEET);
  if (!allSheet) return { success: false, message: '@ALL sheet not found.' };
  // Shared cache, so an Agent login does not add another full read.
  const allData = getAllSheetValues_();
  const loginEmail = normalizeIdentity_(signedInEmail);
  const matches = [];

  for (let i = 1; i < allData.length; i++) {
    const row = allData[i];
    const rowEmail = normalizeIdentity_(row[2]); // @ALL column C
    if (!rowEmail || rowEmail !== loginEmail) continue;

    matches.push({
      rowNumber: i + 1,
      empCode: (row[0] || '').toString().trim(),
      name: (row[1] || '').toString().trim(),
      email: (row[2] || '').toString().trim(),
      supervisor: (row[3] || '').toString().trim(),
      bu: (row[4] || '').toString().trim(),
      buGroup: (row[5] || '').toString().trim(),
      status: (row[6] || '').toString().trim()
    });
  }

  if (matches.length === 0) {
    return {
      success: false,
      message:
        'Agent mapping not found. Your signed-in email (' + signedInEmail +
        ') must exactly match an email in @ALL column C.'
    };
  }

  if (matches.length > 1) {
    return {
      success: false,
      message:
        'Duplicate Agent mapping found. Your email appears in more than one @ALL row. ' +
        'Please contact an administrator.'
    };
  }

  if (matches[0].status.toLowerCase() !== 'active') {
    return {
      success: false,
      message: 'Your employee roster status is not Active. Please contact an administrator.'
    };
  }

  if (!matches[0].empCode) {
    return {
      success: false,
      message: 'Your @ALL roster row does not contain an Emp Code.'
    };
  }

  return { success: true, agent: matches[0] };
}

// ============ SERVER-SIDE ROLE VERIFICATION ============
function userHasRole_(user, role) {
  if (!user) return false;
  const roles = user.roles && user.roles.length ? user.roles : [user.role];
  return roles.indexOf(role) > -1;
}

function verifyUser(expectedRole) {
  const res = getCurrentUser();
  if (!res.success) throw new Error(res.message);
  if (expectedRole && !userHasRole_(res.user, expectedRole)) {
    throw new Error('Access Denied: You do not have ' + expectedRole + ' privileges.');
  }
  return res.user;
}

function verifyAllowedRoles_(allowedRoles) {
  const user = verifyUser();
  const allowed = allowedRoles.some(function (role) {
    return userHasRole_(user, role);
  });
  if (!allowed) {
    throw new Error(
      'View-only account: this action is not available for the ' +
      (user.role || 'unknown') + ' role.'
    );
  }
  return user;
}

function normalizeIdentity_(value) {
  return (value || '').toString().toLowerCase().replace(/\s+/g, '').trim();
}

// IMPORTANT: Agent filtering is performed on the server, not only in the browser.
// The resolved Agent email and Emp Code must both match the @ALL row. Supervisor,
// Agent name, and BU are never used to decide which row the Agent can receive.
function isOwnAgentRow_(row, user) {
  if (!row || !user || user.role !== 'Agent') return false;

  const userEmail = normalizeIdentity_(user.email);
  const rowEmail = normalizeIdentity_(row[2]);
  const userEmpCode = normalizeIdentity_(user.empCode);
  const rowEmpCode = normalizeIdentity_(row[0]);

  return !!(
    userEmail &&
    rowEmail &&
    userEmail === rowEmail &&
    userEmpCode &&
    rowEmpCode &&
    userEmpCode === rowEmpCode
  );
}

// ============ GET AGENTS (Active only, current month start onwards) ============
// All roles share the date window controlled by ROSTER_CURRENT_MONTH_ONLY.
// BU Group is not returned anymore because the app no longer shows that column.
function getAgents() {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager', 'Agent', 'Viewer']);
  const sheet = SS.getSheetByName(ALL_SHEET);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const tz = Session.getScriptTimeZone();

  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const currentMonthKey = todayIso.slice(0, 7);
  // The shift grid starts at the first of the current month for every role.
  const monthStartIso = currentMonthKey + '-01';

  const dateColumns = [];
  for (let i = 10; i < headers.length; i++) {
    let parsed = null;
    if (headers[i] instanceof Date) {
      parsed = headers[i];
    } else if (headers[i]) {
      const candidate = new Date(headers[i]);
      if (!isNaN(candidate)) parsed = candidate;
    }
    if (!parsed) continue;

    const iso = Utilities.formatDate(parsed, tz, 'yyyy-MM-dd');
    // Nothing before the 1st of the current month.
    if (iso < monthStartIso) continue;
    if (ROSTER_CURRENT_MONTH_ONLY && iso.slice(0, 7) !== currentMonthKey) continue;

    dateColumns.push({
      index: i,
      iso: iso,
      display: Utilities.formatDate(parsed, tz, 'dd-MMM'),
      day: Utilities.formatDate(parsed, tz, 'EEE'),
      dayFull: Utilities.formatDate(parsed, tz, 'EEEE')
    });
  }

  const normalize = str => (str || '').toString().toLowerCase().replace(/\s+/g, '').trim();
  const operationalBUs = getOperationalBUGroups_(user);
  const userBUsNorm = operationalBUs.map(normalize);

  // The response carries shift values as small numbers in a shared dictionary.
  // Without this the JSON repeats every date key and every shift string for every
  // employee, which is the main reason a large roster took long to load.
  const shiftDictionary = [''];
  const shiftIndex = { '': 0 };
  function shiftCodeFor_(value) {
    const text = (value === null || value === undefined) ? '' : value.toString();
    if (!text) return 0;
    if (Object.prototype.hasOwnProperty.call(shiftIndex, text)) return shiftIndex[text];
    shiftDictionary.push(text);
    shiftIndex[text] = shiftDictionary.length - 1;
    return shiftDictionary.length - 1;
  }

  const agents = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const empCode = row[0];
    if (!empCode) continue;

    // Active agents only.
    if ((row[6] || '').toString().trim().toLowerCase() !== 'active') continue;

    const bu = (row[4] || '').toString().trim();
    const buNorm = normalize(bu);

    if (user.role === 'Agent') {
      if (!isOwnAgentRow_(row, user)) continue;
    } else if (user.role === 'Supervisor') {
      if (!userBUsNorm.includes('all') && !userBUsNorm.includes(buNorm)) continue;
    }

    // One small integer per date column, aligned with the dates array.
    const shiftCodes = dateColumns.map(function (dc) {
      return shiftCodeFor_(row[dc.index]);
    });

    if (user.role === 'Agent') {
      // Only identity and shift data is returned to an Agent.
      agents.push({
        empCode: empCode,
        name: row[1],
        shiftCodes: shiftCodes
      });
    } else if (user.role === 'Viewer') {
      agents.push({
        empCode: empCode,
        name: row[1],
        supervisor: row[3],
        bu: bu,
        shiftCodes: shiftCodes
      });
    } else {
      agents.push({
        empCode: empCode,
        name: row[1],
        email: row[2],
        supervisor: row[3],
        bu: bu,
        status: row[6],
        shiftCodes: shiftCodes
      });
    }
  }

  return {
    agents: agents,
    dates: dateColumns.map(function (dc) { return { iso: dc.iso, display: dc.display }; }),
    shiftDictionary: shiftDictionary,
    syncState: readAppSyncState_(),
    user: user,
    todayIso: todayIso,
    monthLabel: Utilities.formatDate(new Date(), tz, 'MMMM yyyy'),
    currentMonthOnly: ROSTER_CURRENT_MONTH_ONLY
  };
}

// ============ TWO-STAGE REQUEST WORKFLOW HELPERS ============
function ensureRequestWorkflowColumns_(sheet) {
  const headers = {
    13: 'Employee BU',
    14: 'Manager Emails',
    15: 'Manager Status',
    16: 'Manager Action By',
    17: 'Manager Action Time',
    18: 'Admin Status',
    19: 'Admin Action By',
    20: 'Admin Action Time',
    21: 'Requester Email',
    22: 'Manager Approval Token',
    23: 'Manager Token Expires',
    24: 'Manager Token Used',
    25: 'Admin Approval Token',
    26: 'Admin Token Expires',
    27: 'Admin Token Used',
    28: 'Group ID'
  };

  Object.keys(headers).forEach(function (columnNumber) {
    const column = Number(columnNumber);
    if (!sheet.getRange(1, column).getValue()) {
      sheet.getRange(1, column).setValue(headers[column]);
    }
  });
}

function normalizeBU_(value) {
  return (value || '').toString().toLowerCase().replace(/\s+/g, '').trim();
}

// ============ PER EXECUTION SHEET CACHE ============
// One Apps Script run can validate many employees, for example a request with
// 200 changes. Without a cache that means hundreds of full sheet reads, which is
// what made large submissions slow. These caches hold one read per sheet per
// execution. Any code that WRITES to @ALL must call invalidateAllSheetCache_().
let ALL_SHEET_CACHE_ = null;
let USERS_SHEET_CACHE_ = null;
let MANAGERS_BY_BU_CACHE_ = null;

function getAllSheetValues_() {
  if (ALL_SHEET_CACHE_) return ALL_SHEET_CACHE_.values;

  const sheet = SS.getSheetByName(ALL_SHEET);
  const values = sheet ? sheet.getDataRange().getValues() : [];
  ALL_SHEET_CACHE_ = { values: values, byCode: null };
  return values;
}

function getEmployeeIndex_() {
  const values = getAllSheetValues_();
  if (ALL_SHEET_CACHE_.byCode) return ALL_SHEET_CACHE_.byCode;

  const index = {};
  for (let i = 1; i < values.length; i++) {
    const key = normalizeIdentity_(values[i][0]);
    if (!key || Object.prototype.hasOwnProperty.call(index, key)) continue;
    index[key] = {
      rowNumber: i + 1,
      empCode: (values[i][0] || '').toString().trim(),
      name: (values[i][1] || '').toString().trim(),
      email: (values[i][2] || '').toString().trim(),
      supervisor: (values[i][3] || '').toString().trim(),
      bu: (values[i][4] || '').toString().trim(),
      buGroup: (values[i][5] || '').toString().trim(),
      status: (values[i][6] || '').toString().trim()
    };
  }

  ALL_SHEET_CACHE_.byCode = index;
  return index;
}

// Call this after writing to @ALL, or pass the new snapshot straight in so the
// next read in the same execution does not need another sheet round trip.
function invalidateAllSheetCache_(freshValues) {
  ALL_SHEET_CACHE_ = freshValues
    ? { values: freshValues, byCode: null }
    : null;
}

function getUsersSheetValues_() {
  if (USERS_SHEET_CACHE_) return USERS_SHEET_CACHE_;

  const sheet = SS.getSheetByName(USERS_SHEET);
  USERS_SHEET_CACHE_ = sheet ? sheet.getDataRange().getValues() : [];
  return USERS_SHEET_CACHE_;
}

function findEmployeeForRequest_(empCode) {
  const key = normalizeIdentity_(empCode);
  if (!key) return null;
  const index = getEmployeeIndex_();
  const employee = index[key];
  return employee || null;
}

function getManagersForBU_(bu) {
  const wantedBU = normalizeBU_(bu);
  if (!MANAGERS_BY_BU_CACHE_) MANAGERS_BY_BU_CACHE_ = {};
  if (Object.prototype.hasOwnProperty.call(MANAGERS_BY_BU_CACHE_, wantedBU)) {
    return MANAGERS_BY_BU_CACHE_[wantedBU];
  }

  const data = getUsersSheetValues_();
  const managersByEmail = {};

  for (let i = 1; i < data.length; i++) {
    const roles = parseRolesFromCell_(data[i][1]);
    if (roles.indexOf('Manager') === -1) continue;

    const groups = parseBUGroups_(data[i][3]).map(normalizeBU_);
    if (groups.indexOf('all') === -1 && groups.indexOf(wantedBU) === -1) continue;

    const email = (data[i][0] || '').toString().trim();
    const emailKey = normalizeIdentity_(email);
    if (!emailKey) continue;

    managersByEmail[emailKey] = {
      email: email,
      name: (data[i][2] || '').toString().trim() || getViewerDisplayName_(email)
    };
  }

  const result = Object.keys(managersByEmail).map(function (emailKey) {
    return managersByEmail[emailKey];
  });
  MANAGERS_BY_BU_CACHE_[wantedBU] = result;
  return result;
}

function getSupervisorNamesForBUs_(buGroups) {
  const sheet = SS.getSheetByName(USERS_SHEET);
  if (!sheet) return [];
  const data = getUsersSheetValues_();
  const wanted = (buGroups || []).map(normalizeBU_);
  const includeAll = wanted.indexOf('all') > -1;
  const names = [];

  for (let i = 1; i < data.length; i++) {
    if (parseRolesFromCell_(data[i][1]).indexOf('Supervisor') === -1) continue;
    const supervisorBUs = parseBUGroups_(data[i][3]).map(normalizeBU_);
    const overlaps = includeAll || supervisorBUs.indexOf('all') > -1 ||
      supervisorBUs.some(function (bu) { return wanted.indexOf(bu) > -1; });
    if (!overlaps) continue;
    const name = (data[i][2] || '').toString().trim();
    if (name) names.push(name);
  }
  return uniqueValues_(names);
}

// Run manually as Admin after changing Manager rows. It reports active @ALL BUs
// with no Manager or more than one Manager mapping.
function validateManagerBUMapping() {
  verifyUser('Admin');
  const data = getAllSheetValues_();
  const buMap = {};

  for (let i = 1; i < data.length; i++) {
    const empCode = (data[i][0] || '').toString().trim();
    const status = (data[i][6] || '').toString().trim().toLowerCase();
    const bu = (data[i][4] || '').toString().trim();
    if (!empCode || status !== 'active' || !bu) continue;
    buMap[normalizeBU_(bu)] = bu;
  }

  const mapping = [];
  const uncovered = [];
  const multipleManagers = [];

  Object.keys(buMap).sort().forEach(function (buKey) {
    const bu = buMap[buKey];
    const managers = getManagersForBU_(bu);
    const entry = {
      bu: bu,
      managers: managers.map(function (manager) {
        return manager.name + ' <' + manager.email + '>';
      })
    };
    mapping.push(entry);
    if (managers.length === 0) uncovered.push(bu);
    if (managers.length > 1) multipleManagers.push(entry);
  });

  const result = {
    success: uncovered.length === 0 && multipleManagers.length === 0,
    mapping: mapping,
    uncoveredBUs: uncovered,
    multipleManagerBUs: multipleManagers,
    message:
      uncovered.length === 0 && multipleManagers.length === 0
        ? 'Every active @ALL BU maps to exactly one Manager.'
        : 'Manager mapping needs review: ' + uncovered.length +
          ' uncovered BU(s), ' + multipleManagers.length + ' BU(s) with multiple Managers.'
  };
  console.log(JSON.stringify(result, null, 2));
  return result;
}

function getOperationalBUGroups_(user) {
  if (userHasRole_(user, 'Admin')) return ['ALL'];

  let groups = [];
  if (userHasRole_(user, 'Supervisor')) {
    groups = groups.concat(user.supervisorBuGroups || []);
  }
  if (userHasRole_(user, 'Manager')) {
    groups = groups.concat(user.managerBuGroups || []);
  }
  if (groups.length === 0) groups = groups.concat(user.buGroups || []);
  return uniqueValues_(groups);
}

function supervisorCanAccessBU_(user, bu) {
  if (userHasRole_(user, 'Admin')) return true;
  const normalizedGroups = getOperationalBUGroups_(user).map(normalizeBU_);
  return normalizedGroups.indexOf('all') > -1 || normalizedGroups.indexOf(normalizeBU_(bu)) > -1;
}

function getWebAppUrl_() {
  try {
    return ScriptApp.getService().getUrl() || '';
  } catch (err) {
    return '';
  }
}

function createApprovalToken_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function getApprovalTokenExpiry_() {
  return new Date(new Date().getTime() + EMAIL_APPROVAL_TOKEN_HOURS * 60 * 60 * 1000);
}

function getEmailApprovalUrl_(token) {
  const baseUrl = getWebAppUrl_();
  if (!baseUrl || !token) return '';
  const separator = baseUrl.indexOf('?') > -1 ? '&' : '?';
  return baseUrl + separator + 'approvalToken=' + encodeURIComponent(token);
}

function findRequestByApprovalToken_(token) {
  if (!token) return null;
  const sheet = SS.getSheetByName(REQUESTS_SHEET);
  ensureRequestWorkflowColumns_(sheet);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][REQ_COL.MANAGER_APPROVAL_TOKEN - 1] === token) {
      return { sheet: sheet, data: data, row: data[i], rowIndex: i + 1, stage: 'Manager' };
    }
    if (data[i][REQ_COL.ADMIN_APPROVAL_TOKEN - 1] === token) {
      return { sheet: sheet, data: data, row: data[i], rowIndex: i + 1, stage: 'Admin' };
    }
  }
  return null;
}

function getEmailApprovalDetails(token) {
  const user = verifyUser();
  const found = findRequestByApprovalToken_(token);
  if (!found) return { success: false, message: 'Invalid or unknown approval link.' };

  const row = found.row;
  const now = new Date();
  let expires;
  let used;
  let authorized = false;
  let stageReady = false;

  if (found.stage === 'Manager') {
    expires = row[REQ_COL.MANAGER_TOKEN_EXPIRES - 1];
    used = row[REQ_COL.MANAGER_TOKEN_USED - 1];
    const assignedEmails = (row[REQ_COL.MANAGER_EMAILS - 1] || '')
      .toString().split(',').map(normalizeIdentity_).filter(function (email) { return email; });
    authorized = userHasRole_(user, 'Manager') &&
      assignedEmails.indexOf(normalizeIdentity_(user.email)) > -1;
    stageReady = row[REQ_COL.STATUS - 1] === 'Pending Manager';
  } else {
    expires = row[REQ_COL.ADMIN_TOKEN_EXPIRES - 1];
    used = row[REQ_COL.ADMIN_TOKEN_USED - 1];
    const allowedAdmins = ADMIN_APPROVER_EMAILS.map(normalizeIdentity_);
    authorized = userHasRole_(user, 'Admin') &&
      allowedAdmins.indexOf(normalizeIdentity_(user.email)) > -1;
    stageReady = ['Pending Admin', 'Pending'].indexOf(row[REQ_COL.STATUS - 1]) > -1;
  }

  if (!authorized) {
    return { success: false, message: 'This approval link is not assigned to your signed-in account.' };
  }
  if (used) {
    return { success: false, message: 'This approval link has already been used.' };
  }
  if (expires && new Date(expires).getTime() < now.getTime()) {
    return { success: false, message: 'This approval link has expired. Open the full tool instead.' };
  }
  if (!stageReady) {
    return { success: false, message: 'This request is no longer pending at your approval stage.' };
  }

  const group = resolveRequestGroup_(found.data, row[REQ_COL.ID - 1]);
  const groupRows = group ? group.rows : [row];
  const requestData = requestDataFromGroup_(groupRows);
  const summary = describeRequestChanges_(requestData.changes);

  return {
    success: true,
    canApprove: true,
    message: 'Ready for approval.',
    stage: found.stage,
    requestId: requestData.id,
    requestedBy: requestData.requestedBy,
    bu: requestData.bu,
    changeCount: summary.changeCount,
    agentCount: summary.agentCount,
    dateCount: summary.dateCount,
    changes: requestData.changes,
    empCode: requestData.changes[0].empCode,
    empName: requestData.changes[0].empName,
    date: requestData.changes[0].date,
    oldShift: requestData.changes[0].oldShift,
    newShift: requestData.changes[0].newShift,
    reason: requestData.changes[0].reason
  };
}

function processEmailApproval(token) {
  const details = getEmailApprovalDetails(token);
  if (!details.success || !details.canApprove) return details;

  if (details.stage === 'Manager') {
    const result = processManagerRequest(details.requestId, 'Approve');
    if (result.success) result.message = 'Manager approval completed. The request was sent to Admin.';
    return result;
  }

  const result = processRequest(details.requestId, 'Approve');
  if (result.success) result.message = 'Final Admin approval completed successfully.';
  return result;
}

function escapeHtml_(value) {
  return (value === null || value === undefined ? '' : value.toString())
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function buildRequestEmailHtml_(title, requestData, instruction, approvalToken) {
  const url = getWebAppUrl_();
  const approvalUrl = getEmailApprovalUrl_(approvalToken);
  const changes = requestData.changes && requestData.changes.length
    ? requestData.changes
    : [{
        empCode: requestData.empCode,
        empName: requestData.empName,
        bu: requestData.bu,
        date: requestData.date,
        oldShift: requestData.oldShift,
        newShift: requestData.newShift,
        reason: requestData.reason
      }];

  const summary = describeRequestChanges_(changes);
  const countText = summary.changeCount === 1
    ? '1 shift change'
    : summary.changeCount + ' shift changes';

  const approvalHtml = approvalUrl
    ? '<p style="margin-top:20px;"><a href="' + escapeHtml_(approvalUrl) + '" ' +
      'style="background:#059669;color:#fff;text-decoration:none;padding:11px 18px;' +
      'border-radius:6px;display:inline-block;font-weight:bold;">Review and Approve</a></p>' +
      '<p style="font-size:12px;color:#6b7280;">The button opens a secure confirmation page. Approval occurs only after you click Approve Request on that page.' +
      (summary.changeCount > 1 ? ' One click approves all ' + summary.changeCount + ' changes in this request.' : '') + '</p>'
    : '';
  const linkHtml = url
    ? '<p><a href="' + escapeHtml_(url) + '" ' +
      'style="color:#2563eb;text-decoration:none;">Open Full Roaster Zetwerk Tool</a></p>'
    : '<p><b>Open your existing Roaster Zetwerk web-app link to review this request.</b></p>';

  // One row per employee, one column per date.
  const pivot = buildRequestChangesPivot_(changes);
  const MAX_EMAIL_DATE_COLUMNS = 31;
  const MAX_EMAIL_EMPLOYEE_ROWS = 60;
  const shownDates = pivot.dates.slice(0, MAX_EMAIL_DATE_COLUMNS);
  const shownEmployees = pivot.employees.slice(0, MAX_EMAIL_EMPLOYEE_ROWS);
  const cellStyle = 'border:1px solid #e5e7eb;padding:4px 6px;';
  const headStyle = cellStyle + 'background:#F3F5F8;white-space:nowrap;';

  const headCells = '<th style="' + headStyle + '">BU</th>' +
    '<th style="' + headStyle + '">Emp Code</th>' +
    '<th style="' + headStyle + '">Name</th>' +
    shownDates.map(function (date) {
      return '<th style="' + headStyle + 'text-align:center;">' +
        escapeHtml_(formatRosterUploadDate_(date)) + '</th>';
    }).join('');

  const tableRows = shownEmployees.map(function (employee) {
    const byDate = pivot.grid[employee.key] || {};
    const dateCells = shownDates.map(function (date) {
      const shift = byDate[date] || '';
      return '<td style="' + cellStyle + 'text-align:center;">' +
        (shift ? escapeHtml_(shift) : '-') + '</td>';
    }).join('');

    return '<tr>' +
      '<td style="' + cellStyle + '">' + escapeHtml_(employee.bu) + '</td>' +
      '<td style="' + cellStyle + '">' + escapeHtml_(employee.empCode) + '</td>' +
      '<td style="' + cellStyle + '">' + escapeHtml_(employee.empName) + '</td>' +
      dateCells + '</tr>';
  }).join('');

  const reasonList = uniqueValues_(changes.map(function (change) { return change.reason; }))
    .filter(function (reason) { return reason; });

  const summaryRows =
    '<tr><td style="padding:5px 12px 5px 0;"><b>Request ID</b></td><td>' + escapeHtml_(requestData.id) + '</td></tr>' +
    '<tr><td style="padding:5px 12px 5px 0;"><b>Requested By</b></td><td>' + escapeHtml_(requestData.requestedBy) + '</td></tr>' +
    '<tr><td style="padding:5px 12px 5px 0;"><b>Total Changes</b></td><td>' + escapeHtml_(countText) + '</td></tr>' +
    '<tr><td style="padding:5px 12px 5px 0;"><b>Agents</b></td><td>' + summary.agentCount + '</td></tr>' +
    '<tr><td style="padding:5px 12px 5px 0;"><b>Dates</b></td><td>' + summary.dateCount + '</td></tr>' +
    '<tr><td style="padding:5px 12px 5px 0;"><b>BUs</b></td><td>' + escapeHtml_(summary.buList || '-') + '</td></tr>' +
    (reasonList.length ? '<tr><td style="padding:5px 12px 5px 0;"><b>Reason</b></td><td>' +
      escapeHtml_(reasonList.join(' | ')) + '</td></tr>' : '');

  return '<div style="font-family:Arial,sans-serif;color:#172033;line-height:1.5;">' +
    '<h2 style="font-size:18px;">' + escapeHtml_(title) + '</h2>' +
    '<p>' + escapeHtml_(instruction) + '</p>' +
    '<table style="border-collapse:collapse;">' + summaryRows + '</table>' +
    '<p style="margin-top:14px;"><b>One row per employee, one column per date.</b> A dash means no change for that date.</p>' +
    '<div style="overflow-x:auto;">' +
    '<table style="border-collapse:collapse;font-size:12px;">' +
    '<thead><tr>' + headCells + '</tr></thead><tbody>' + tableRows + '</tbody></table>' +
    '</div>' +
    (pivot.employees.length > MAX_EMAIL_EMPLOYEE_ROWS
      ? '<p>Showing the first ' + MAX_EMAIL_EMPLOYEE_ROWS + ' of ' + pivot.employees.length +
        ' employees. Open the tool for the full request.</p>' : '') +
    (pivot.dates.length > MAX_EMAIL_DATE_COLUMNS
      ? '<p>Showing the first ' + MAX_EMAIL_DATE_COLUMNS + ' of ' + pivot.dates.length +
        ' dates. Open the tool for the full request.</p>' : '') +
    approvalHtml + linkHtml +
    '<p style="font-size:12px;color:#6b7280;">Sign in with the Google account that received this email. Forwarding the email does not transfer approval access.</p>' +
    '</div>';
}

function buildRequestEmailText_(title, requestData, instruction, approvalToken) {
  const changes = requestData.changes && requestData.changes.length
    ? requestData.changes
    : [{ empCode: requestData.empCode, empName: requestData.empName, date: requestData.date, newShift: requestData.newShift }];
  const summary = describeRequestChanges_(changes);
  const approvalUrl = getEmailApprovalUrl_(approvalToken);

  const changeLines = changes.slice(0, 60).map(function (change) {
    return ' - ' + change.empName + ' (' + change.empCode + ') ' + change.date + ' -> ' + change.newShift;
  }).join('\n');

  return instruction + '\n' +
    'Request: ' + requestData.id + '\n' +
    'Requested by: ' + requestData.requestedBy + '\n' +
    'Changes: ' + summary.changeCount + ' | Agents: ' + summary.agentCount +
    ' | Dates: ' + summary.dateCount + '\n' +
    'BUs: ' + (summary.buList || '-') + '\n\n' +
    changeLines +
    (changes.length > 60 ? '\n ...and ' + (changes.length - 60) + ' more changes.' : '') + '\n' +
    (approvalUrl ? '\nReview and approve: ' + approvalUrl + '\n' : '') +
    '\nYou can also open Roaster Zetwerk in the tool.';
}

function sendManagerRequestEmail_(managerEmails, requestData, approvalToken) {
  if (!managerEmails || managerEmails.length === 0) return '';
  try {
    MailApp.sendEmail({
      to: managerEmails.join(','),
      subject: '[Roaster Zetwerk] Manager approval required - ' + requestData.id,
      body: buildRequestEmailText_(
        'Manager approval required',
        requestData,
        'A shift-change request requires your Manager approval.',
        approvalToken
      ),
      htmlBody: buildRequestEmailHtml_(
        'Manager approval required',
        requestData,
        'A Supervisor raised a shift-change request. Approve through the secure email button or open Manager Approvals in the tool.',
        approvalToken
      ),
      name: 'Roaster Zetwerk'
    });
    return '';
  } catch (err) {
    console.error('Manager email failed: ' + err.message);
    return err.message;
  }
}

function sendAdminRequestEmail_(requestData, managerActionBy, directToAdmin, approvalToken) {
  try {
    const instruction = directToAdmin
      ? (managerActionBy === 'Manager requester'
          ? 'The requester is a Manager, so Manager approval was skipped and this request now requires Admin approval.'
          : 'The requester is also the mapped Manager, so Manager approval was skipped and this request now requires Admin approval.')
      : 'Manager ' + managerActionBy + ' approved this request. It now requires final Admin approval.';

    MailApp.sendEmail({
      to: ADMIN_APPROVER_EMAILS.join(','),
      subject: '[Roaster Zetwerk] Admin approval required - ' + requestData.id,
      body: buildRequestEmailText_(
        'Final Admin approval required',
        requestData,
        'A shift-change request requires final Admin approval.',
        approvalToken
      ),
      htmlBody: buildRequestEmailHtml_(
        'Final Admin approval required',
        requestData,
        instruction + ' Approve through the secure email button or open Requests in the tool.',
        approvalToken
      ),
      name: 'Roaster Zetwerk'
    });
    return '';
  } catch (err) {
    console.error('Admin email failed: ' + err.message);
    return err.message;
  }
}

// Short date label used in the roster upload email, e.g. 2026-10-04 -> 04-Oct.
function formatRosterUploadDate_(isoDate) {
  const match = (isoDate || '').toString().trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) return (isoDate || '').toString();

  const months = [
    'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
    'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'
  ];

  return match[3] + '-' + months[Number(match[2]) - 1];
}

// Rearranges pending upload rows into one row per employee and one column per
// date, so the email matches the in-app Upload preview and the Admin batch view.
function buildRosterUploadPivot_(rows) {
  const dates = [];
  const dateSeen = {};
  const employees = [];
  const employeeIndex = {};
  const grid = {};

  (rows || []).forEach(function (row) {
    const bu = (row[3] || '').toString().trim();
    const empCode = (row[4] || '').toString().trim();
    const empName = (row[5] || '').toString().trim();
    const dateKey = (row[6] || '').toString().trim();
    const shift = (row[7] || '').toString().trim();
    const key = normalizeIdentity_(empCode) || ('NAME:' + normalizeIdentity_(empName));
    if (!key) return;

    if (!Object.prototype.hasOwnProperty.call(employeeIndex, key)) {
      employeeIndex[key] = employees.length;
      employees.push({ bu: bu, empCode: empCode, empName: empName, key: key });
      grid[key] = {};
    }

    if (dateKey && !dateSeen[dateKey]) {
      dateSeen[dateKey] = true;
      dates.push(dateKey);
    }
    if (dateKey) grid[key][dateKey] = shift;
  });

  dates.sort();
  return { dates: dates, employees: employees, grid: grid };
}

function sendAdminRosterUploadEmail_(batchId, uploader, rows) {
  try {
    const url = getWebAppUrl_();
    const uniqueBUs = uniqueValues_(rows.map(function (row) { return row[3]; }));
    const uniqueEmployees = uniqueValues_(rows.map(function (row) { return row[4]; }));

    // One row per employee, one column per date.
    const pivot = buildRosterUploadPivot_(rows);
    const MAX_EMAIL_DATE_COLUMNS = 31;
    const MAX_EMAIL_EMPLOYEE_ROWS = 100;
    const shownDates = pivot.dates.slice(0, MAX_EMAIL_DATE_COLUMNS);
    const shownEmployees = pivot.employees.slice(0, MAX_EMAIL_EMPLOYEE_ROWS);

    const cellStyle = 'border:1px solid #e5e7eb;padding:4px 6px;';
    const headStyle = cellStyle + 'background:#F3F5F8;white-space:nowrap;';

    const headCells = '<th style="' + headStyle + '">BU</th>' +
      '<th style="' + headStyle + '">Emp Code</th>' +
      '<th style="' + headStyle + '">Name</th>' +
      shownDates.map(function (date) {
        return '<th style="' + headStyle + 'text-align:center;">' +
          escapeHtml_(formatRosterUploadDate_(date)) + '</th>';
      }).join('');

    const tableRows = shownEmployees.map(function (employee) {
      const byDate = pivot.grid[employee.key] || {};
      const dateCells = shownDates.map(function (date) {
        const shift = byDate[date] || '';
        return '<td style="' + cellStyle + 'text-align:center;">' +
          (shift ? escapeHtml_(shift) : '-') + '</td>';
      }).join('');

      return '<tr>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(employee.bu) + '</td>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(employee.empCode) + '</td>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(employee.empName) + '</td>' +
        dateCells + '</tr>';
    }).join('');

    const linkHtml = url
      ? '<p style="margin-top:20px;"><a href="' + escapeHtml_(url) + '" ' +
        'style="background:#2563eb;color:#fff;text-decoration:none;padding:10px 16px;' +
        'border-radius:6px;display:inline-block;">Open Roaster Zetwerk</a></p>'
      : '<p><b>Open your existing Roaster Zetwerk link and select Upload Roster.</b></p>';

    const htmlBody = '<div style="font-family:Arial,sans-serif;color:#172033;line-height:1.5;">' +
      '<h2 style="font-size:18px;">New roster upload submitted</h2>' +
      '<p>A roster upload is waiting for Admin review.</p>' +
      '<p><b>Batch ID:</b> ' + escapeHtml_(batchId) + '<br>' +
      '<b>Uploaded By:</b> ' + escapeHtml_(uploader.name) + ' (' + escapeHtml_(uploader.email) + ')<br>' +
      '<b>Total Changes:</b> ' + rows.length + '<br>' +
      '<b>Employees:</b> ' + uniqueEmployees.length + '<br>' +
      '<b>BUs:</b> ' + escapeHtml_(uniqueBUs.join(', ')) + '</p>' +
      '<p><b>One row per employee, one column per date.</b> A dash means no change was submitted for that date.</p>' +
      '<div style="overflow-x:auto;">' +
      '<table style="border-collapse:collapse;font-size:12px;">' +
      '<thead><tr>' + headCells + '</tr></thead><tbody>' + tableRows + '</tbody></table>' +
      '</div>' +
      (pivot.employees.length > MAX_EMAIL_EMPLOYEE_ROWS
        ? '<p>Showing the first ' + MAX_EMAIL_EMPLOYEE_ROWS + ' of ' + pivot.employees.length +
          ' employees. Open the tool for the full batch.</p>'
        : '') +
      (pivot.dates.length > MAX_EMAIL_DATE_COLUMNS
        ? '<p>Showing the first ' + MAX_EMAIL_DATE_COLUMNS + ' of ' + pivot.dates.length +
          ' dates. Open the tool for the full batch.</p>'
        : '') +
      linkHtml + '</div>';

    MailApp.sendEmail({
      to: ADMIN_APPROVER_EMAILS.join(','),
      subject: '[Roaster Zetwerk] New roster upload - ' + batchId,
      body:
        'A roster upload is waiting for Admin review.\n' +
        'Batch: ' + batchId + '\nUploaded by: ' + uploader.name +
        '\nChanges: ' + rows.length + '\nBUs: ' + uniqueBUs.join(', ') +
        '\nOpen Roaster Zetwerk and select Upload Roster.',
      htmlBody: htmlBody,
      name: 'Roaster Zetwerk'
    });
    return '';
  } catch (err) {
    console.error('Roster upload Admin email failed: ' + err.message);
    return err.message;
  }
}

// ============ ROSTER UPLOAD REJECTION: REMARKS EMAIL ============
// Rejecting an upload request always needs a written reason. The same remarks are
// emailed to the person who uploaded the roster, together with a greeting, so the
// Admin never has to explain the rejection separately.

function getEmailGreeting_(date) {
  const hour = Number(Utilities.formatDate(date || new Date(), Session.getScriptTimeZone(), 'H'));
  if (hour < 12) return 'Good morning';
  if (hour < 17) return 'Good afternoon';
  return 'Good evening';
}

// Resolves who uploaded a pending row. Column J holds the uploader email; rows saved
// before that column existed fall back to a Users sheet name match (A=Email, C=Name).
function resolvePendingUploaderEmail_(uploaderName, uploaderEmail) {
  const direct = (uploaderEmail || '').toString().trim();
  if (direct && direct.indexOf('@') > -1) return direct;

  const wantedName = normalizeIdentity_(uploaderName);
  if (!wantedName) return '';

  const users = getUsersSheetValues_();
  for (let i = 1; i < users.length; i++) {
    if (normalizeIdentity_(users[i][2]) !== wantedName) continue;
    const email = (users[i][0] || '').toString().trim();
    if (email && email.indexOf('@') > -1) return email;
  }
  return '';
}

// Sends the rejection email. Returns { sentTo, error } so the caller can report a
// failure back to the Admin without losing the rejection itself.
function sendRosterUploadRejectionEmail_(batchId, uploaderName, uploaderEmail, remarks, changes, rejectedBy) {
  const email = resolvePendingUploaderEmail_(uploaderName, uploaderEmail);
  if (!email) {
    return {
      sentTo: '',
      error: 'Rejection saved, but the uploader email was not found, so no email was sent.'
    };
  }

  try {
    const now = new Date();
    const tz = Session.getScriptTimeZone();
    const greeting = getEmailGreeting_(now);
    const whenText = Utilities.formatDate(now, tz, 'dd-MMM-yyyy HH:mm');
    const uploaderLabel = (uploaderName || '').toString().trim() || 'Colleague';
    const changeList = changes || [];
    const MAX_EMAIL_ROWS = 50;
    const shownChanges = changeList.slice(0, MAX_EMAIL_ROWS);
    const url = getWebAppUrl_();

    const cellStyle = 'border:1px solid #e5e7eb;padding:4px 8px;';
    const headStyle = cellStyle + 'background:#F3F5F8;text-align:left;white-space:nowrap;';

    const detailRow = function (label, value) {
      return '<tr>' +
        '<td style="padding:4px 14px 4px 0;color:#475569;"><b>' + escapeHtml_(label) + '</b></td>' +
        '<td style="padding:4px 0;">' + escapeHtml_(value) + '</td>' +
        '</tr>';
    };

    const changeRows = shownChanges.map(function (change) {
      return '<tr>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(change.empCode || '') + '</td>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(change.empName || '') + '</td>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(change.bu || '') + '</td>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(formatRosterUploadDate_(change.date)) + '</td>' +
        '<td style="' + cellStyle + '">' + escapeHtml_(change.newShift || '-') + '</td>' +
        '</tr>';
    }).join('');

    const changeTable = shownChanges.length
      ? '<table style="border-collapse:collapse;font-size:12px;margin:0 0 10px;">' +
        '<thead><tr>' +
        '<th style="' + headStyle + '">Emp Code</th>' +
        '<th style="' + headStyle + '">Name</th>' +
        '<th style="' + headStyle + '">BU</th>' +
        '<th style="' + headStyle + '">Date</th>' +
        '<th style="' + headStyle + '">Uploaded Shift</th>' +
        '</tr></thead><tbody>' + changeRows + '</tbody></table>' +
        (changeList.length > MAX_EMAIL_ROWS
          ? '<p style="font-size:12px;color:#475569;margin:0 0 14px;">Showing the first ' +
            MAX_EMAIL_ROWS + ' of ' + changeList.length +
            ' entries. Open Roaster Zetwerk to see the full batch.</p>'
          : '')
      : '';

    const linkHtml = url
      ? '<p style="margin:0 0 14px;"><a href="' + escapeHtml_(url) + '" ' +
        'style="background:#2563eb;color:#fff;text-decoration:none;padding:10px 16px;' +
        'border-radius:6px;display:inline-block;">Open Roaster Zetwerk</a></p>'
      : '<p style="margin:0 0 14px;">Open your existing Roaster Zetwerk link and choose Upload Roaster.</p>';

    const htmlBody = '<div style="font-family:Arial,sans-serif;color:#172033;line-height:1.55;">' +
      '<p style="margin:0 0 12px;">Dear ' + escapeHtml_(uploaderLabel) + ',</p>' +
      '<p style="margin:0 0 14px;">' + escapeHtml_(greeting) + ',</p>' +
      '<h2 style="font-size:18px;margin:0 0 10px;">Your roster upload request was rejected</h2>' +
      '<p style="margin:0 0 12px;">The roster you uploaded through <b>Roaster Zetwerk</b> has been ' +
      '<b style="color:#B91C1C;">rejected</b> by the Admin team. The details of the upload and the ' +
      'reason for rejection are given below.</p>' +
      '<table style="border-collapse:collapse;font-size:13px;margin:0 0 14px;">' +
      detailRow('Batch ID', batchId) +
      detailRow('Uploaded By', uploaderLabel) +
      detailRow('Rejected By', rejectedBy || 'Admin') +
      detailRow('Rejected On', whenText) +
      detailRow('Entries Rejected', String(changeList.length)) +
      '</table>' +
      '<p style="margin:0 0 6px;"><b>Reason for rejection (remarks)</b></p>' +
      '<div style="border-left:4px solid #DC2626;background:#FEF2F2;padding:10px 14px;' +
      'font-size:13px;white-space:pre-wrap;margin:0 0 16px;border-radius:4px;">' +
      escapeHtml_(remarks) + '</div>' +
      (changeTable ? '<p style="margin:0 0 6px;"><b>Rejected roster entries</b></p>' + changeTable : '') +
      '<p style="margin:0 0 6px;"><b>What to do next</b></p>' +
      '<ol style="margin:0 0 14px 18px;padding:0;font-size:13px;">' +
      '<li>Review the remarks above with your Supervisor or Manager.</li>' +
      '<li>Correct the roster file accordingly.</li>' +
      '<li>Upload the corrected roster again in Roaster Zetwerk.</li>' +
      '</ol>' +
      '<p style="margin:0 0 14px;font-size:13px;">If you believe the rejection is incorrect or you need ' +
      'more details, please reply to this email or contact the Admin team for clarity.</p>' +
      linkHtml +
      '<p style="margin:16px 0 0;">Warm regards,<br><b>Roaster Zetwerk Team</b></p>' +
      '<p style="font-size:11px;color:#64748b;margin:10px 0 0;">This is an automated message from ' +
      'Roaster Zetwerk. Uploads must be submitted through the tool.</p>' +
      '</div>';

    const textChanges = shownChanges.map(function (change) {
      return ' - ' + (change.empCode || '') + ' ' + (change.empName || '') +
        (change.bu ? ' [' + change.bu + ']' : '') + ' ' +
        formatRosterUploadDate_(change.date) + ' -> ' + (change.newShift || '-');
    }).join('\n');

    MailApp.sendEmail({
      to: email,
      subject: '[Roaster Zetwerk] Roster upload rejected - ' + batchId,
      body:
        'Dear ' + uploaderLabel + ',\n' +
        greeting + ',\n\n' +
        'Your roster upload through Roaster Zetwerk has been rejected by the Admin team.\n\n' +
        'Batch ID: ' + batchId + '\n' +
        'Rejected By: ' + (rejectedBy || 'Admin') + '\n' +
        'Rejected On: ' + whenText + '\n' +
        'Entries Rejected: ' + changeList.length + '\n\n' +
        'Reason for rejection (remarks):\n' + remarks + '\n\n' +
        (textChanges ? 'Rejected roster entries:\n' + textChanges + '\n' +
          (changeList.length > MAX_EMAIL_ROWS
            ? ' ...and ' + (changeList.length - MAX_EMAIL_ROWS) + ' more entries.\n'
            : '') + '\n' : '') +
        'What to do next:\n' +
        '1. Review the remarks above with your Supervisor or Manager.\n' +
        '2. Correct the roster file accordingly.\n' +
        '3. Upload the corrected roster again in Roaster Zetwerk.\n\n' +
        'If you believe the rejection is incorrect or you need more details, please reply to this ' +
        'email or contact the Admin team for clarity.\n\n' +
        'Warm regards,\nRoaster Zetwerk Team\n' +
        (url ? '\nOpen Roaster Zetwerk: ' + url + '\n' : ''),
      htmlBody: htmlBody,
      name: 'Roaster Zetwerk'
    });

    return { sentTo: email, error: '' };
  } catch (err) {
    console.error('Roster upload rejection email failed: ' + err.message);
    return {
      sentTo: '',
      error: 'Rejection saved, but the email to the uploader failed: ' + err.message
    };
  }
}

// ============ REQUEST GROUPS (ONE REQUEST CAN HOLD MANY CHANGES) ============
// A request is stored as one row per change. All rows of one submitted request
// share the same Group ID, so a Manager or Admin approves the whole request once
// instead of approving every change separately.
const MAX_CHANGES_PER_REQUEST = 200;

function normalizeRequestDateIso_(value, tz) {
  if (!value && value !== 0) return '';
  if (value instanceof Date) return Utilities.formatDate(value, tz, 'yyyy-MM-dd');
  let s = value.toString().trim();
  if (!s) return '';
  s = s.replace(/\s+\d{1,2}:\d{2}(?::\d{2})?.*$/, '').trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;

  // DD-MM-YYYY or DD/MM/YYYY or DD.MM.YYYY
  const dmy = s.match(/^(\d{1,2})[-\/\.](\d{1,2})[-\/\.](\d{2,4})$/);
  if (dmy) {
    let p1 = Number(dmy[1]), p2 = Number(dmy[2]), p3 = Number(dmy[3]);
    if (p3 < 100) p3 = (p3 < 70 ? 2000 : 1900) + p3;
    let day = p1, mon = p2;
    if (p1 <= 12 && p2 > 12) { day = p2; mon = p1; }
    if (mon >= 1 && mon <= 12 && day >= 1 && day <= 31) {
      return p3 + '-' + String(mon).padStart(2, '0') + '-' + String(day).padStart(2, '0');
    }
  }

  // DD-MMM-YYYY or DD-MMM-YY
  const dmyText = s.match(/^(\d{1,2})[-\/\s\.]([A-Za-z]+)[-\/\s\.](\d{2,4})$/);
  if (dmyText) {
    const months = { jan:1, feb:2, mar:3, apr:4, may:5, jun:6, jul:7, aug:8, sep:9, oct:10, nov:11, dec:12 };
    const mStr = dmyText[2].toLowerCase().slice(0, 3);
    const mon = months[mStr];
    if (mon) {
      let y = Number(dmyText[3]);
      if (y < 100) y = (y < 70 ? 2000 : 1900) + y;
      const day = Number(dmyText[1]);
      return y + '-' + String(mon).padStart(2, '0') + '-' + String(day).padStart(2, '0');
    }
  }

  const parsed = new Date(s);
  if (!isNaN(parsed) && parsed.getFullYear() >= 2020 && parsed.getFullYear() <= 2050) {
    return Utilities.formatDate(parsed, tz, 'yyyy-MM-dd');
  }
  return '';
}

function requestGroupKey_(row) {
  const groupId = (row[REQ_COL.GROUP_ID - 1] || '').toString().trim();
  if (groupId) return groupId;
  return (row[REQ_COL.ID - 1] || '').toString().trim();
}

// Accepts either a group id or any single Request ID and returns every row of
// that request. Older requests have no Group ID, so each row is its own group
// and behaves exactly like before.
function resolveRequestGroup_(data, idOrGroupId) {
  const wanted = (idOrGroupId || '').toString().trim();
  if (!wanted) return null;

  let key = '';
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[REQ_COL.ID - 1]) continue;
    if ((row[REQ_COL.ID - 1] || '').toString().trim() === wanted) {
      key = requestGroupKey_(row);
      break;
    }
    if (requestGroupKey_(row) === wanted) {
      key = wanted;
      break;
    }
  }
  if (!key) return null;

  const rows = [];
  const rowIndexes = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[REQ_COL.ID - 1]) continue;
    if (requestGroupKey_(row) === key) {
      rows.push(row);
      rowIndexes.push(i);
    }
  }
  return { key: key, rows: rows, rowIndexes: rowIndexes };
}

// Payload used by emails and by the approval screens.
function requestDataFromGroup_(groupRows) {
  const tz = Session.getScriptTimeZone();
  const changes = groupRows.map(function (row) {
    return {
      empCode: row[REQ_COL.EMP_CODE - 1],
      empName: row[REQ_COL.EMP_NAME - 1],
      bu: row[REQ_COL.EMPLOYEE_BU - 1],
      date: normalizeRequestDateIso_(row[REQ_COL.DATE - 1], tz),
      oldShift: row[REQ_COL.OLD_SHIFT - 1],
      newShift: row[REQ_COL.NEW_SHIFT - 1],
      reason: row[REQ_COL.REASON - 1] || ''
    };
  });
  const first = groupRows[0];
  return {
    id: requestGroupKey_(first),
    requestedBy: first[REQ_COL.REQUESTED_BY - 1],
    requesterEmail: first[REQ_COL.REQUESTER_EMAIL - 1] || '',
    bu: uniqueValues_(changes.map(function (change) { return change.bu; })).join(', '),
    changes: changes,
    changeCount: changes.length
  };
}

// Arranges the changes of one request as: one row per employee, one column per date.
function buildRequestChangesPivot_(changes) {
  const dates = [];
  const dateSeen = {};
  const employees = [];
  const employeeIndex = {};
  const grid = {};

  (changes || []).forEach(function (change) {
    const empCode = (change.empCode || '').toString().trim();
    const empName = (change.empName || '').toString().trim();
    const key = normalizeIdentity_(empCode) || ('NAME:' + normalizeIdentity_(empName));
    const dateKey = (change.date || '').toString().trim();
    if (!key) return;

    if (!Object.prototype.hasOwnProperty.call(employeeIndex, key)) {
      employeeIndex[key] = employees.length;
      employees.push({ bu: change.bu, empCode: empCode, empName: empName, key: key });
      grid[key] = {};
    }
    if (dateKey && !dateSeen[dateKey]) {
      dateSeen[dateKey] = true;
      dates.push(dateKey);
    }
    if (dateKey) grid[key][dateKey] = change.newShift;
  });

  dates.sort();
  return { dates: dates, employees: employees, grid: grid };
}

function describeRequestChanges_(changes) {
  const uniqueAgents = uniqueValues_(changes.map(function (change) { return change.empCode; }));
  const uniqueDates = uniqueValues_(changes.map(function (change) { return change.date; }));
  return {
    changeCount: changes.length,
    agentCount: uniqueAgents.length,
    dateCount: uniqueDates.length,
    buList: uniqueValues_(changes.map(function (change) { return change.bu; })).join(', ')
  };
}

// ============ RAISE SHIFT CHANGE REQUEST ============
// Accepts either one change ({empCode, date, ...}) or many changes in a single
// request ({changes: [{empCode, date, newShift, reason}, ...]}).
function raiseRequest(req) {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const isAdminRequester = userHasRole_(user, 'Admin');
  const isManagerRequester = userHasRole_(user, 'Manager');

  let rawChanges = [];
  if (req && req.changes && req.changes.length) {
    rawChanges = req.changes;
  } else if (req && req.empCode && req.date) {
    rawChanges = [req];
  }

  if (rawChanges.length === 0) {
    return { success: false, message: 'No shift changes were submitted.' };
  }
  if (rawChanges.length > MAX_CHANGES_PER_REQUEST) {
    return {
      success: false,
      message: 'One request can hold up to ' + MAX_CHANGES_PER_REQUEST +
        ' changes. Please split this into smaller requests.'
    };
  }

  const changes = [];
  const errors = [];
  const managerEmailMap = {};

  rawChanges.forEach(function (change, index) {
    const label = (change.empCode || ('row ' + (index + 1))) +
      (change.date ? ' / ' + change.date : '');

    const employee = findEmployeeForRequest_(change.empCode);
    if (!employee) {
      errors.push(label + ': employee not found in @ALL');
      return;
    }
    if (!isAdminRequester && !supervisorCanAccessBU_(user, employee.bu)) {
      errors.push(employee.empCode + ': outside your BU access');
      return;
    }

    const dateIso = normalizeRequestDateIso_(change.date, tz);
    if (!dateIso) {
      errors.push(employee.empCode + ': invalid date');
      return;
    }
    if (!isAdminRequester && dateIso <= todayStr) {
      errors.push(employee.empCode + ' ' + dateIso + ': only tomorrow onwards is allowed');
      return;
    }

    const newShift = (change.newShift || '').toString().trim();
    if (!newShift) {
      errors.push(employee.empCode + ' ' + dateIso + ': new shift is empty');
      return;
    }
    const oldShift = (change.oldShift || '').toString().trim();
    if (oldShift && oldShift === newShift) {
      errors.push(employee.empCode + ' ' + dateIso + ': new shift is same as old shift');
      return;
    }

    if (!isAdminRequester && !isManagerRequester) {
      const managers = getManagersForBU_(employee.bu);
      if (managers.length === 0) {
        errors.push(employee.empCode + ': no Manager configured in Users for BU "' + employee.bu + '"');
        return;
      }
      managers.forEach(function (manager) {
        managerEmailMap[normalizeIdentity_(manager.email)] = manager.email;
      });
    }

    changes.push({
      empCode: employee.empCode,
      empName: employee.name,
      bu: employee.bu,
      date: dateIso,
      oldShift: oldShift,
      newShift: newShift,
      reason: (change.reason || '').toString().trim()
    });
  });

  if (errors.length > 0) {
    return {
      success: false,
      message: 'Nothing was submitted because ' + errors.length +
        ' change(s) could not be accepted. First problem: ' + errors[0],
      errors: errors
    };
  }
  if (changes.length === 0) {
    return { success: false, message: 'No valid shift changes were submitted.' };
  }

  const sheet = SS.getSheetByName(REQUESTS_SHEET);
  ensureRequestWorkflowColumns_(sheet);

  const groupId = 'GRP-' + now.getTime() + '-' + Utilities.getUuid().slice(0, 8);
  const managerEmails = Object.keys(managerEmailMap).map(function (key) {
    return managerEmailMap[key];
  });
  const requesterIsMappedManager = managerEmails.some(function (email) {
    return normalizeIdentity_(email) === normalizeIdentity_(user.email);
  });

  let overallStatus = 'Pending Admin';
  let managerStatus = 'Not Required';
  let managerActionBy = '';
  let managerActionTime = '';
  let adminStatus = 'Pending';
  let directToAdmin = true;
  let managerApprovalToken = '';
  let managerTokenExpires = '';
  let adminApprovalToken = '';
  let adminTokenExpires = '';

  if (isAdminRequester) {
    adminApprovalToken = createApprovalToken_();
    adminTokenExpires = getApprovalTokenExpiry_();
  } else if (isManagerRequester || requesterIsMappedManager) {
    // Manager-role requesters (and mapped Managers requesting as Supervisors)
    // skip Manager approval and go directly to Admin.
    overallStatus = 'Pending Admin';
    managerStatus = 'Skipped - Requester Is Manager';
    managerActionBy = isManagerRequester ? 'Manager requester' : 'Auto-skipped';
    managerActionTime = now;
    adminStatus = 'Pending';
    directToAdmin = true;
    adminApprovalToken = createApprovalToken_();
    adminTokenExpires = getApprovalTokenExpiry_();
  } else {
    overallStatus = 'Pending Manager';
    managerStatus = 'Pending';
    adminStatus = 'Waiting for Manager';
    directToAdmin = false;
    managerApprovalToken = createApprovalToken_();
    managerTokenExpires = getApprovalTokenExpiry_();
  }

  const managerEmailsCell = managerEmails.join(',');

  const rows = changes.map(function (change) {
    const requestId = 'REQ-' + now.getTime() + '-' + Utilities.getUuid().slice(0, 8);
    return [
      requestId,                  // A - Request ID
      now,                        // B - Timestamp
      user.name,                  // C - Requested By
      change.empCode,             // D
      change.empName,             // E
      change.date,                // F
      change.oldShift,            // G
      change.newShift,            // H
      change.reason,              // I
      overallStatus,              // J
      '',                         // K - Last action by
      '',                         // L - Last action time
      change.bu,                  // M - Employee BU
      managerEmailsCell,          // N - Manager Emails
      managerStatus,              // O - Manager Status
      managerActionBy,            // P
      managerActionTime,          // Q
      adminStatus,                // R
      '',                         // S
      '',                         // T
      user.email,                 // U - Requester Email
      managerApprovalToken,       // V
      managerTokenExpires,        // W
      '',                         // X
      adminApprovalToken,         // Y
      adminTokenExpires,          // Z
      '',                         // AA
      groupId                     // AB - Group ID
    ];
  });

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

  const requestData = {
    id: groupId,
    requestedBy: user.name,
    requesterEmail: user.email,
    bu: uniqueValues_(changes.map(function (change) { return change.bu; })).join(', '),
    changes: changes,
    changeCount: changes.length
  };

  let emailError = '';
  if (directToAdmin) {
    emailError = sendAdminRequestEmail_(requestData, managerActionBy, !isAdminRequester, adminApprovalToken);
  } else {
    emailError = sendManagerRequestEmail_(managerEmails, requestData, managerApprovalToken);
  }

  const summary = describeRequestChanges_(changes);
  const countText = changes.length === 1
    ? '1 shift change'
    : changes.length + ' shift changes (' + summary.agentCount + ' agent(s), ' + summary.dateCount + ' date(s))';

  let message;
  if (isAdminRequester) {
    message = 'Request submitted for Admin approval: ' + countText + '.';
  } else if (directToAdmin) {
    message = 'Request submitted directly for Admin approval' +
      (isManagerRequester ? ' because the requester is a Manager' : ' because the requester is the mapped Manager') +
      ': ' + countText + '.';
  } else {
    message = 'Request submitted for Manager approval: ' + countText + '.';
  }

  const response = {
    success: true,
    requestId: groupId,
    status: overallStatus,
    changeCount: changes.length,
    message: message,
    emailWarning: emailError
      ? 'Request was saved, but notification email failed: ' + emailError
      : ''
  };

  return withAppEvent_(response, 'request-raised', ['requests']);
}

// ============ GET REQUESTS ============
// Returns one entry per request (not per change). Older single-change rows
// become one-change requests, so nothing looks different for past data.
function getRequests(options) {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const opts = options || {};
  const limit = Math.min(Math.max(Number(opts.limit) || REQUEST_PAGE_SIZE_DEFAULT, 1), REQUEST_PAGE_SIZE_MAX);
  const offset = Math.max(Number(opts.offset) || 0, 0);
  const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
  ensureRequestWorkflowColumns_(reqSheet);
  const data = reqSheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();

  // BU lookups come from the shared @ALL cache instead of a second full read.
  const employeeIndex = getEmployeeIndex_();
  const empBUMap = {};
  Object.keys(employeeIndex).forEach(function (key) {
    empBUMap[key] = employeeIndex[key].bu;
  });

  const userNameNorm = normalizeIdentity_(user.name);
  const userEmailNorm = normalizeIdentity_(user.email);
  const isAdmin = userHasRole_(user, 'Admin');
  const scopedToSelf = !isAdmin &&
    (userHasRole_(user, 'Supervisor') || userHasRole_(user, 'Manager'));

  const groups = {};
  const order = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[REQ_COL.ID - 1]) continue;

    if (scopedToSelf) {
      const requesterEmail = normalizeIdentity_(row[REQ_COL.REQUESTER_EMAIL - 1]);
      const legacyNameMatch = normalizeIdentity_(row[REQ_COL.REQUESTED_BY - 1]) === userNameNorm;
      if (requesterEmail ? requesterEmail !== userEmailNorm : !legacyNameMatch) continue;
    }

    const key = requestGroupKey_(row);
    if (!groups[key]) {
      groups[key] = [];
      order.push(key);
    }
    groups[key].push(row);
  }

  // Newest first, then one page at a time so a long history cannot slow the page.
  const newestFirst = order.slice().reverse();
  const counts = { total: newestFirst.length, pendingManager: 0, pendingAdmin: 0, approved: 0, rejected: 0 };
  newestFirst.forEach(function (key) {
    const status = (groups[key][0][REQ_COL.STATUS - 1] || '').toString();
    if (status === 'Pending Manager') counts.pendingManager++;
    else if (status === 'Pending Admin' || status === 'Pending') counts.pendingAdmin++;
    else if (status === 'Approved') counts.approved++;
    else if (status.toLowerCase().indexOf('rejected') > -1) counts.rejected++;
  });
  const pageKeys = newestFirst.slice(offset, offset + limit);

  const list = pageKeys.map(function (key) {
    const groupRows = groups[key];
    const first = groupRows[0];
    const data1 = requestDataFromGroup_(groupRows);
    const changes = data1.changes.map(function (change) {
      const bu = change.bu || empBUMap[normalizeIdentity_(change.empCode)] || '';
      return {
        empCode: change.empCode,
        empName: change.empName,
        bu: bu,
        date: change.date,
        oldShift: change.oldShift,
        newShift: change.newShift,
        reason: change.reason
      };
    });

    const summary = describeRequestChanges_(changes);
    const uniqueBUs = uniqueValues_(changes.map(function (change) { return change.bu; }));
    const uniqueNames = uniqueValues_(changes.map(function (change) { return change.empName; }));
    const uniqueDates = uniqueValues_(changes.map(function (change) { return change.date; }));
    const uniqueNewShifts = uniqueValues_(changes.map(function (change) { return change.newShift; }));
    const uniqueOldShifts = uniqueValues_(changes.map(function (change) { return change.oldShift; }));

    return {
      id: key,
      groupId: key,
      timestamp: first[REQ_COL.TIMESTAMP - 1]
        ? Utilities.formatDate(new Date(first[REQ_COL.TIMESTAMP - 1]), tz, 'dd-MMM-yy HH:mm')
        : '',
      supervisor: first[REQ_COL.REQUESTED_BY - 1],
      requesterEmail: first[REQ_COL.REQUESTER_EMAIL - 1] || '',
      changeCount: summary.changeCount,
      agentCount: summary.agentCount,
      dateCount: summary.dateCount,
      changes: changes,
      dates: uniqueDates,
      bus: uniqueBUs,
      empCodes: uniqueValues_(changes.map(function (change) { return change.empCode; })),
      empNames: uniqueNames,
      empCode: summary.changeCount === 1 ? changes[0].empCode : (summary.changeCount + ' changes'),
      empName: summary.changeCount === 1
        ? uniqueNames[0]
        : (summary.agentCount + ' agent' + (summary.agentCount === 1 ? '' : 's')),
      bu: uniqueBUs.length === 1 ? uniqueBUs[0] : (uniqueBUs.length + ' BUs'),
      date: summary.changeCount === 1
        ? uniqueDates[0]
        : (summary.dateCount + ' date' + (summary.dateCount === 1 ? '' : 's')),
      oldShift: summary.changeCount === 1 ? (changes[0].oldShift || '-') : 'Multiple',
      newShift: summary.changeCount === 1 ? changes[0].newShift : (uniqueNewShifts.length === 1 ? uniqueNewShifts[0] : 'Multiple'),
      reason: summary.changeCount === 1 ? (changes[0].reason || '') : '',
      allReasons: uniqueValues_(changes.map(function (change) { return change.reason; })).join(' | '),
      status: first[REQ_COL.STATUS - 1] || 'Pending',
      actionBy: first[REQ_COL.ACTION_BY - 1],
      actionTime: first[REQ_COL.ACTION_TIME - 1]
        ? Utilities.formatDate(new Date(first[REQ_COL.ACTION_TIME - 1]), tz, 'dd-MMM-yy HH:mm')
        : '',
      managerEmails: (first[REQ_COL.MANAGER_EMAILS - 1] || '').toString(),
      managerStatus: first[REQ_COL.MANAGER_STATUS - 1] || '',
      managerActionBy: first[REQ_COL.MANAGER_ACTION_BY - 1] || '',
      managerActionTime: first[REQ_COL.MANAGER_ACTION_TIME - 1]
        ? Utilities.formatDate(new Date(first[REQ_COL.MANAGER_ACTION_TIME - 1]), tz, 'dd-MMM-yy HH:mm')
        : '',
      adminStatus: first[REQ_COL.ADMIN_STATUS - 1] || '',
      adminActionBy: first[REQ_COL.ADMIN_ACTION_BY - 1] || '',
      adminActionTime: first[REQ_COL.ADMIN_ACTION_TIME - 1]
        ? Utilities.formatDate(new Date(first[REQ_COL.ADMIN_ACTION_TIME - 1]), tz, 'dd-MMM-yy HH:mm')
        : '',
      uniqueOldShifts: uniqueOldShifts
    };
  });

  return {
    requests: list,
    total: newestFirst.length,
    counts: counts,
    offset: offset,
    limit: limit,
    hasMore: offset + list.length < newestFirst.length,
    user: user,
    syncState: readAppSyncState_()
  };
}

// ============ MANAGER APPROVAL QUEUE ============
// One entry per request. A request that holds 15 changes is approved once.
function getManagerRequests(options) {
  const user = verifyUser('Manager');
  const opts = options || {};
  const limit = Math.min(Math.max(Number(opts.limit) || REQUEST_PAGE_SIZE_DEFAULT, 1), REQUEST_PAGE_SIZE_MAX);
  const offset = Math.max(Number(opts.offset) || 0, 0);
  const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
  ensureRequestWorkflowColumns_(reqSheet);
  const data = reqSheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  const userEmail = normalizeIdentity_(user.email);

  const groups = {};
  const order = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[REQ_COL.ID - 1]) continue;

    const assignedEmails = (row[REQ_COL.MANAGER_EMAILS - 1] || '')
      .toString()
      .split(',')
      .map(normalizeIdentity_)
      .filter(function (email) { return email; });
    if (assignedEmails.indexOf(userEmail) === -1) continue;

    const key = requestGroupKey_(row);
    if (!groups[key]) {
      groups[key] = [];
      order.push(key);
    }
    groups[key].push(row);
  }

  const newestFirst = order.slice().reverse();
  const counts = { total: newestFirst.length, pending: 0, approved: 0, rejected: 0 };
  newestFirst.forEach(function (key) {
    const status = (groups[key][0][REQ_COL.STATUS - 1] || '').toString();
    if (status === 'Pending Manager') counts.pending++;
    else if (status === 'Approved') counts.approved++;
    else if (status.toLowerCase().indexOf('rejected') > -1) counts.rejected++;
  });
  const pageKeys = newestFirst.slice(offset, offset + limit);

  const list = pageKeys.map(function (key) {
    const groupRows = groups[key];
    const first = groupRows[0];
    const data1 = requestDataFromGroup_(groupRows);
    const summary = describeRequestChanges_(data1.changes);
    const uniqueBUs = uniqueValues_(data1.changes.map(function (change) { return change.bu; }));
    const uniqueNames = uniqueValues_(data1.changes.map(function (change) { return change.empName; }));
    const uniqueDates = uniqueValues_(data1.changes.map(function (change) { return change.date; }));
    const uniqueNewShifts = uniqueValues_(data1.changes.map(function (change) { return change.newShift; }));

    return {
      id: key,
      groupId: key,
      timestamp: first[REQ_COL.TIMESTAMP - 1]
        ? Utilities.formatDate(new Date(first[REQ_COL.TIMESTAMP - 1]), tz, 'dd-MMM-yy HH:mm')
        : '',
      supervisor: first[REQ_COL.REQUESTED_BY - 1],
      requesterEmail: first[REQ_COL.REQUESTER_EMAIL - 1] || '',
      changeCount: summary.changeCount,
      agentCount: summary.agentCount,
      dateCount: summary.dateCount,
      changes: data1.changes,
      dates: uniqueDates,
      bus: uniqueBUs,
      empCodes: uniqueValues_(data1.changes.map(function (change) { return change.empCode; })),
      empNames: uniqueNames,
      empCode: summary.changeCount === 1 ? data1.changes[0].empCode : (summary.changeCount + ' changes'),
      empName: summary.changeCount === 1
        ? uniqueNames[0]
        : (summary.agentCount + ' agent' + (summary.agentCount === 1 ? '' : 's')),
      bu: uniqueBUs.length === 1 ? uniqueBUs[0] : (uniqueBUs.length + ' BUs'),
      date: summary.changeCount === 1
        ? uniqueDates[0]
        : (summary.dateCount + ' date' + (summary.dateCount === 1 ? '' : 's')),
      oldShift: summary.changeCount === 1 ? (data1.changes[0].oldShift || '-') : 'Multiple',
      newShift: summary.changeCount === 1
        ? data1.changes[0].newShift
        : (uniqueNewShifts.length === 1 ? uniqueNewShifts[0] : 'Multiple'),
      reason: summary.changeCount === 1 ? (data1.changes[0].reason || '') : '',
      allReasons: uniqueValues_(data1.changes.map(function (change) { return change.reason; })).join(' | '),
      status: first[REQ_COL.STATUS - 1],
      managerStatus: first[REQ_COL.MANAGER_STATUS - 1],
      managerActionBy: first[REQ_COL.MANAGER_ACTION_BY - 1] || '',
      managerActionTime: first[REQ_COL.MANAGER_ACTION_TIME - 1]
        ? Utilities.formatDate(new Date(first[REQ_COL.MANAGER_ACTION_TIME - 1]), tz, 'dd-MMM-yy HH:mm')
        : '',
      adminStatus: first[REQ_COL.ADMIN_STATUS - 1] || ''
    };
  });

  return {
    requests: list,
    total: newestFirst.length,
    counts: counts,
    offset: offset,
    limit: limit,
    hasMore: offset + list.length < newestFirst.length,
    user: user,
    syncState: readAppSyncState_()
  };
}

function processManagerRequest(requestId, action) {
  const user = verifyUser('Manager');
  if (['Approve', 'Reject'].indexOf(action) === -1) {
    return { success: false, message: 'Invalid Manager action.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let response;
  let adminEmailData = null;

  try {
    const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
    ensureRequestWorkflowColumns_(reqSheet);
    const data = reqSheet.getDataRange().getValues();
    const userEmail = normalizeIdentity_(user.email);
    const now = new Date();
    const group = resolveRequestGroup_(data, requestId);

    if (!group) {
      response = { success: false, message: 'Request not found.' };
    } else {
      const first = group.rows[0];
      const assignedEmails = (first[REQ_COL.MANAGER_EMAILS - 1] || '')
        .toString()
        .split(',')
        .map(normalizeIdentity_)
        .filter(function (email) { return email; });

      const notPending = group.rows.filter(function (row) {
        return row[REQ_COL.STATUS - 1] !== 'Pending Manager';
      });

      if (assignedEmails.indexOf(userEmail) === -1) {
        response = { success: false, message: 'This request is not assigned to you.' };
      } else if (notPending.length > 0) {
        response = { success: false, message: 'This request is no longer pending Manager approval.' };
      } else {
        const approved = action === 'Approve';
        const adminApprovalToken = approved ? createApprovalToken_() : '';
        const adminTokenExpires = approved ? getApprovalTokenExpiry_() : '';

        const auditSheet = SS.getSheetByName(AUDIT_SHEET);

        group.rowIndexes.forEach(function (sheetIndex, position) {
          const row = group.rows[position];
          const sheetRow = sheetIndex + 1;

          reqSheet.getRange(sheetRow, REQ_COL.STATUS).setValue(approved ? 'Pending Admin' : 'Rejected');
          reqSheet.getRange(sheetRow, REQ_COL.ACTION_BY).setValue(user.name);
          reqSheet.getRange(sheetRow, REQ_COL.ACTION_TIME).setValue(now);
          reqSheet.getRange(sheetRow, REQ_COL.MANAGER_STATUS).setValue(approved ? 'Approved' : 'Rejected');
          reqSheet.getRange(sheetRow, REQ_COL.MANAGER_ACTION_BY).setValue(user.name);
          reqSheet.getRange(sheetRow, REQ_COL.MANAGER_ACTION_TIME).setValue(now);
          reqSheet.getRange(sheetRow, REQ_COL.MANAGER_TOKEN_USED).setValue(now);
          reqSheet.getRange(sheetRow, REQ_COL.ADMIN_STATUS).setValue(approved ? 'Pending' : 'Not Required');

          if (approved) {
            reqSheet.getRange(sheetRow, REQ_COL.ADMIN_APPROVAL_TOKEN).setValue(adminApprovalToken);
            reqSheet.getRange(sheetRow, REQ_COL.ADMIN_TOKEN_EXPIRES).setValue(adminTokenExpires);
            reqSheet.getRange(sheetRow, REQ_COL.ADMIN_TOKEN_USED).clearContent();
          }

          auditSheet.appendRow([
            now,
            approved ? 'Manager Approved' : 'Manager Rejected',
            row[REQ_COL.REQUESTED_BY - 1],
            row[REQ_COL.EMP_CODE - 1],
            row[REQ_COL.EMP_NAME - 1],
            row[REQ_COL.DATE - 1],
            row[REQ_COL.OLD_SHIFT - 1],
            row[REQ_COL.NEW_SHIFT - 1],
            user.name,
            row[REQ_COL.REASON - 1]
          ]);
        });

        if (approved) {
          adminEmailData = {
            request: requestDataFromGroup_(group.rows),
            managerName: user.name,
            approvalToken: adminApprovalToken
          };
        }

        const loop = group.rows.length;
        const summary = describeRequestChanges_(requestDataFromGroup_(group.rows).changes);
        const countText = loop === 1
          ? '1 shift change'
          : loop + ' shift changes (' + summary.agentCount + ' agent(s), ' + summary.dateCount + ' date(s))';

        response = {
          success: true,
          changeCount: loop,
          message: approved
            ? countText + ' approved and sent to Admin.'
            : countText + ' rejected.'
        };
      }
    }

    if (!response) response = { success: false, message: 'Request not found.' };
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  if (!response.success) return response;

  let emailError = '';
  if (adminEmailData) {
    emailError = sendAdminRequestEmail_(
      adminEmailData.request,
      adminEmailData.managerName,
      false,
      adminEmailData.approvalToken
    );
  }
  if (emailError) response.emailWarning = 'Request was updated, but Admin email failed: ' + emailError;

  return withAppEvent_(
    response,
    action === 'Approve' ? 'manager-approved-request' : 'manager-rejected-request',
    ['requests', 'audit']
  );
}

// Writes one request group into @ALL, the Requests sheet and the Audit Log.
// The caller must already hold the script lock.
function applyAdminActionToGroup_(group, action, user, now) {
  const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
  const allSheet = SS.getSheetByName(ALL_SHEET);
  const auditSheet = SS.getSheetByName(AUDIT_SHEET);
  const tz = Session.getScriptTimeZone();
  // One read for the whole operation, shared with the rest of this execution.
  const allData = getAllSheetValues_();
  const headers = allData[0];
  const applied = { count: 0, errors: [] };

  group.rowIndexes.forEach(function (sheetIndex, position) {
    const row = group.rows[position];
    const sheetRow = sheetIndex + 1;
    const currentStatus = row[REQ_COL.STATUS - 1];

    if (['Pending Admin', 'Pending'].indexOf(currentStatus) === -1) {
      applied.errors.push((row[REQ_COL.ID - 1] || '') + ': not pending Admin approval');
      return;
    }

    const empCode = row[REQ_COL.EMP_CODE - 1];
    const empName = row[REQ_COL.EMP_NAME - 1];
    const reqDate = row[REQ_COL.DATE - 1];
    const oldShift = row[REQ_COL.OLD_SHIFT - 1];
    const newShift = row[REQ_COL.NEW_SHIFT - 1];
    const supervisor = row[REQ_COL.REQUESTED_BY - 1];
    const reason = row[REQ_COL.REASON - 1];
    let finalOldShift = oldShift;

    if (action === 'Approve') {
      const targetDateStr = normalizeRequestDateIso_(reqDate, tz);

      let dateCol = -1;
      for (let c = 10; c < headers.length; c++) {
        if (normalizeRequestDateIso_(headers[c], tz) === targetDateStr) {
          dateCol = c;
          break;
        }
      }

      let empRow = -1;
      const wantedCode = normalizeIdentity_(empCode);
      for (let r = 1; r < allData.length; r++) {
        if (normalizeIdentity_(allData[r][0]) === wantedCode) {
          empRow = r + 1;
          break;
        }
      }

      if (dateCol === -1) {
        applied.errors.push(empCode + ' ' + targetDateStr + ': date not found in @ALL');
        return;
      }
      if (empRow === -1) {
        applied.errors.push(empCode + ': employee not found in @ALL');
        return;
      }

      finalOldShift = allData[empRow - 1][dateCol] || oldShift;
      allSheet.getRange(empRow, dateCol + 1).setValue(newShift);
      // Keep the in-memory snapshot in step so later rows of this same request
      // read the value they just wrote.
      allData[empRow - 1][dateCol] = newShift;
    }

    const finalStatus = action === 'Approve' ? 'Approved' : 'Rejected';
    reqSheet.getRange(sheetRow, REQ_COL.STATUS).setValue(finalStatus);
    reqSheet.getRange(sheetRow, REQ_COL.ACTION_BY).setValue(user.name);
    reqSheet.getRange(sheetRow, REQ_COL.ACTION_TIME).setValue(now);
    reqSheet.getRange(sheetRow, REQ_COL.ADMIN_STATUS).setValue(finalStatus);
    reqSheet.getRange(sheetRow, REQ_COL.ADMIN_ACTION_BY).setValue(user.name);
    reqSheet.getRange(sheetRow, REQ_COL.ADMIN_ACTION_TIME).setValue(now);
    reqSheet.getRange(sheetRow, REQ_COL.ADMIN_TOKEN_USED).setValue(now);

    auditSheet.appendRow([
      now,
      action === 'Approve' ? 'Shift Changed' : 'Request Rejected',
      supervisor,
      empCode,
      empName,
      reqDate,
      finalOldShift,
      action === 'Approve' ? newShift : finalOldShift,
      user.name,
      reason
    ]);
    applied.count++;
  });

  SpreadsheetApp.flush();
  // The sheet changed, so the cache must not serve the pre-write values again.
  // Passing the already patched snapshot avoids another full read.
  if (applied.count > 0) invalidateAllSheetCache_(allData);

  return applied;
}

// ============ APPROVE / REJECT REQUEST (ADMIN) ============
// Approves or rejects a whole request group in one action.
function processRequest(requestId, action) {
  const user = verifyUser('Admin');
  if (['Approve', 'Reject'].indexOf(action) === -1) {
    return { success: false, message: 'Invalid Admin action.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  let response;

  try {
    const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
    ensureRequestWorkflowColumns_(reqSheet);
    const data = reqSheet.getDataRange().getValues();
    const now = new Date();
    const group = resolveRequestGroup_(data, requestId);

    if (!group) {
      response = { success: false, message: 'Request not found.' };
    } else {
      const statuses = uniqueValues_(group.rows.map(function (row) {
        return (row[REQ_COL.STATUS - 1] || '').toString();
      }));

      if (statuses.indexOf('Pending Manager') > -1) {
        response = { success: false, message: 'Awaiting Manager approval.' };
      } else if (statuses.some(function (status) {
        return ['Pending Admin', 'Pending'].indexOf(status) === -1;
      })) {
        response = { success: false, message: 'Already processed.' };
      } else {
        const applied = applyAdminActionToGroup_(group, action, user, now);
        const summary = describeRequestChanges_(requestDataFromGroup_(group.rows).changes);
        const countText = applied.count === 1
          ? '1 shift change'
          : applied.count + ' shift changes (' + summary.agentCount + ' agent(s), ' + summary.dateCount + ' date(s))';

        response = {
          success: true,
          changeCount: applied.count,
          message: countText + ' ' + (action === 'Approve' ? 'approved.' : 'rejected.'),
          errors: applied.errors
        };
        if (applied.errors.length > 0) {
          response.message += ' ' + applied.errors.length + ' change(s) were skipped.';
        }
      }
    }

    if (!response) response = { success: false, message: 'Not found.' };
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  if (!response.success) return response;
  return withAppEvent_(
    response,
    'request-' + action.toLowerCase(),
    action === 'Approve'
      ? ['requests', 'agents', 'roster', 'audit']
      : ['requests', 'audit']
  );
}

// ============ BULK PROCESS REQUESTS (ADMIN) ============
// Each selected id may be a request group id or a single Request ID. The whole
// group is approved or rejected together.
function processBulkRequests(requestIds, action) {
  const user = verifyUser('Admin');
  if (['Approve', 'Reject'].indexOf(action) === -1) {
    return { success: false, message: 'Invalid Admin action.' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const results = { success: 0, failed: 0, changes: 0, errors: [] };

  try {
    const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
    ensureRequestWorkflowColumns_(reqSheet);
    const data = reqSheet.getDataRange().getValues();
    const now = new Date();

    (requestIds || []).forEach(function (requestId) {
      const group = resolveRequestGroup_(data, requestId);
      if (!group) {
        results.failed++;
        results.errors.push(requestId + ': not found');
        return;
      }

      const statuses = uniqueValues_(group.rows.map(function (row) {
        return (row[REQ_COL.STATUS - 1] || '').toString();
      }));

      if (statuses.some(function (status) {
        return ['Pending Admin', 'Pending'].indexOf(status) === -1;
      })) {
        results.failed++;
        results.errors.push(requestId + ': not pending Admin approval');
        return;
      }

      const applied = applyAdminActionToGroup_(group, action, user, now);
      if (applied.count > 0) {
        results.success++;
        results.changes += applied.count;
      }
      if (applied.errors.length > 0) {
        results.failed++;
        results.errors = results.errors.concat(applied.errors);
      }
    });

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const response = {
    success: true,
    changeCount: results.changes,
    message:
      ' ' + results.success + ' request(s) ' + action.toLowerCase() + 'd' +
      ' | ' + results.changes + ' shift change(s)' +
      (results.failed > 0 ? ' | ' + results.failed + ' failed' : ''),
    details: results
  };

  return results.success > 0
    ? withAppEvent_(
        response,
        'requests-bulk-' + action.toLowerCase(),
        action === 'Approve'
          ? ['requests', 'agents', 'roster', 'audit']
          : ['requests', 'audit']
      )
    : response;
}

// ============ DELETE REQUEST ============
// Deletes every row of the request group, so a multi-change request is removed
// in one action.
function deleteRequest(requestId) {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
  ensureRequestWorkflowColumns_(reqSheet);
  const data = reqSheet.getDataRange().getValues();
  const group = resolveRequestGroup_(data, requestId);

  if (!group) return { success: false, message: 'Request not found' };

  // Check ownership: Non-admins can only delete their own requests
  const isAdmin = userHasRole_(user, 'Admin');
  if (!isAdmin) {
    const userNameNorm = normalizeIdentity_(user.name);
    const userEmailNorm = normalizeIdentity_(user.email);
    const firstRow = group.rows[0];
    const requesterEmail = normalizeIdentity_(firstRow[REQ_COL.REQUESTER_EMAIL - 1]);
    const legacyNameMatch = normalizeIdentity_(firstRow[REQ_COL.REQUESTED_BY - 1]) === userNameNorm;
    const isOwner = requesterEmail ? requesterEmail === userEmailNorm : legacyNameMatch;
    if (!isOwner) {
      return { success: false, message: 'Permission denied: You can only delete your own requests.' };
    }
  }

  // Check approval status: Deletion is disabled once approved
  const isApproved = group.rows.some(function (row) {
    const status = (row[REQ_COL.STATUS - 1] || '').toString().trim();
    return status.toLowerCase() === 'approved';
  });
  if (isApproved) {
    return { success: false, message: 'Approved requests cannot be deleted. Deletion is disabled once approved.' };
  }

  const auditSheet = SS.getSheetByName(AUDIT_SHEET);
  const now = new Date();
  const auditEntries = group.rows.map(function (row) {
    return [
      now, 'Request Deleted',
      row[REQ_COL.REQUESTED_BY - 1],
      row[REQ_COL.EMP_CODE - 1],
      row[REQ_COL.EMP_NAME - 1],
      row[REQ_COL.DATE - 1],
      row[REQ_COL.OLD_SHIFT - 1],
      row[REQ_COL.NEW_SHIFT - 1],
      user.name,
      'Deleted (was ' + row[REQ_COL.STATUS - 1] + '): ' + (row[REQ_COL.REASON - 1] || '')
    ];
  });
  if (auditEntries.length > 0) {
    auditSheet.getRange(auditSheet.getLastRow() + 1, 1, auditEntries.length, auditEntries[0].length)
      .setValues(auditEntries);
  }

  const rowsToDelete = group.rowIndexes.map(function (index) { return index + 1; });
  rowsToDelete.sort(function (a, b) { return b - a; }).forEach(function (rowNumber) {
    reqSheet.deleteRow(rowNumber);
  });

  return withAppEvent_(
    {
      success: true,
      changeCount: rowsToDelete.length,
      message: rowsToDelete.length === 1
        ? 'Request deleted successfully'
        : 'Request deleted successfully (' + rowsToDelete.length + ' changes)'
    },
    'request-deleted',
    ['requests', 'audit']
  );
}

function deleteBulkRequests(requestIds) {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const reqSheet = SS.getSheetByName(REQUESTS_SHEET);
  ensureRequestWorkflowColumns_(reqSheet);
  const auditSheet = SS.getSheetByName(AUDIT_SHEET);
  const data = reqSheet.getDataRange().getValues();
  const now = new Date();
  const rowsToDelete = [];
  const auditEntries = [];

  const isAdmin = userHasRole_(user, 'Admin');
  const userNameNorm = normalizeIdentity_(user.name);
  const userEmailNorm = normalizeIdentity_(user.email);
  let skippedApproved = 0;
  let skippedNotOwner = 0;

  (requestIds || []).forEach(function (requestId) {
    const group = resolveRequestGroup_(data, requestId);
    if (!group) return;

    if (!isAdmin) {
      const firstRow = group.rows[0];
      const requesterEmail = normalizeIdentity_(firstRow[REQ_COL.REQUESTER_EMAIL - 1]);
      const legacyNameMatch = normalizeIdentity_(firstRow[REQ_COL.REQUESTED_BY - 1]) === userNameNorm;
      const isOwner = requesterEmail ? requesterEmail === userEmailNorm : legacyNameMatch;
      if (!isOwner) {
        skippedNotOwner++;
        return;
      }
    }

    const isApproved = group.rows.some(function (row) {
      const status = (row[REQ_COL.STATUS - 1] || '').toString().trim();
      return status.toLowerCase() === 'approved';
    });
    if (isApproved) {
      skippedApproved++;
      return;
    }

    group.rowIndexes.forEach(function (index, position) {
      const row = group.rows[position];
      rowsToDelete.push(index + 1);
      auditEntries.push([
        now, 'Request Deleted',
        row[REQ_COL.REQUESTED_BY - 1],
        row[REQ_COL.EMP_CODE - 1],
        row[REQ_COL.EMP_NAME - 1],
        row[REQ_COL.DATE - 1],
        row[REQ_COL.OLD_SHIFT - 1],
        row[REQ_COL.NEW_SHIFT - 1],
        user.name,
        'Bulk delete (was ' + row[REQ_COL.STATUS - 1] + '): ' + (row[REQ_COL.REASON - 1] || '')
      ]);
    });
  });

  if (rowsToDelete.length === 0) {
    if (skippedApproved > 0) {
      return { success: false, message: 'Cannot delete approved request(s). Deletion is disabled once approved.' };
    }
    if (skippedNotOwner > 0) {
      return { success: false, message: 'Permission denied: You can only delete your own requests.' };
    }
    return { success: false, message: 'No eligible requests found to delete.' };
  }

  if (auditEntries.length > 0) {
    auditSheet.getRange(auditSheet.getLastRow() + 1, 1, auditEntries.length, auditEntries[0].length)
      .setValues(auditEntries);
  }
  uniqueValues_(rowsToDelete).sort(function (a, b) { return b - a; }).forEach(function (rowNumber) {
    reqSheet.deleteRow(rowNumber);
  });

  const deletedCount = (requestIds || []).length - skippedApproved - skippedNotOwner;
  let msg = deletedCount + ' request(s) deleted successfully.';
  if (skippedApproved > 0) {
    msg += ' (' + skippedApproved + ' approved request(s) skipped)';
  }

  const response = {
    success: true,
    changeCount: rowsToDelete.length,
    message: msg
  };
  return withAppEvent_(response, 'requests-bulk-deleted', ['requests', 'audit']);
}

function deleteBulkAuditEntries(timestamps) {
  verifyUser('Admin');
  const sheet = SS.getSheetByName(AUDIT_SHEET);
  const data = sheet.getDataRange().getValues();
  const rowsToDelete = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] && timestamps.includes(new Date(data[i][0]).getTime())) rowsToDelete.push(i + 1);
  }
  rowsToDelete.sort((a, b) => b - a).forEach(r => sheet.deleteRow(r));
  const response = { success: true, message: '' + rowsToDelete.length + ' entry(ies) deleted' };
  return rowsToDelete.length > 0
    ? withAppEvent_(response, 'audit-entries-deleted', ['audit'])
    : response;
}

// ============ AUDIT LOG ============
// The audit log grows with every approval, so returning the whole sheet made
// this page slower every week. It now returns one page at a time and does the
// filtering on the server, so the browser only ever holds what it shows.
function getAuditLog(options) {
  verifyUser('Admin');
  const opts = options || {};

  const limit = Math.min(Math.max(Number(opts.limit) || AUDIT_PAGE_SIZE_DEFAULT, 1), AUDIT_PAGE_SIZE_MAX);
  const offset = Math.max(Number(opts.offset) || 0, 0);
  const search = (opts.search || '').toString().trim().toLowerCase();
  const supervisorFilters = (Array.isArray(opts.supervisor) ? opts.supervisor : [opts.supervisor])
    .map(function (value) { return (value || '').toString().trim(); }).filter(Boolean);
  const actionFilters = (Array.isArray(opts.action) ? opts.action : [opts.action])
    .map(function (value) { return (value || '').toString().trim(); }).filter(Boolean);
  const fromIso = (opts.from || '').toString().trim();
  const toIso = (opts.to || '').toString().trim();

  const fromTs = /^\d{4}-\d{2}-\d{2}$/.test(fromIso) ? new Date(fromIso + 'T00:00:00').getTime() : null;
  const toTs = /^\d{4}-\d{2}-\d{2}$/.test(toIso) ? new Date(toIso + 'T00:00:00').getTime() + 86399999 : null;

  const sheet = SS.getSheetByName(AUDIT_SHEET);
  const data = sheet ? sheet.getDataRange().getValues() : [];
  const tz = Session.getScriptTimeZone();

  const supervisors = {};
  const matched = [];

  // Walk backwards so the newest entries come first.
  for (let i = data.length - 1; i >= 1; i--) {
    const row = data[i];
    if (!row[0]) continue;

    const action = (row[1] || '').toString();
    const requestedBy = (row[2] || '').toString();
    const empCode = (row[3] || '').toString();
    const empName = (row[4] || '').toString();
    if (requestedBy) supervisors[requestedBy] = true;

    if (actionFilters.length && actionFilters.indexOf(action) === -1) continue;
    if (supervisorFilters.length && supervisorFilters.indexOf(requestedBy) === -1) continue;
    if (search &&
        empName.toLowerCase().indexOf(search) === -1 &&
        empCode.toLowerCase().indexOf(search) === -1) continue;

    const stamp = new Date(row[0]);
    const timestampRaw = stamp.getTime();
    if (fromTs !== null && timestampRaw < fromTs) continue;
    if (toTs !== null && timestampRaw > toTs) continue;

    matched.push({
      timestamp: Utilities.formatDate(stamp, tz, 'dd-MMM-yy HH:mm'),
      timestampRaw: timestampRaw,
      action: action,
      requestedBy: requestedBy,
      empCode: empCode,
      empName: empName,
      date: row[5] instanceof Date ? Utilities.formatDate(row[5], tz, 'dd-MMM-yy') : row[5],
      oldShift: row[6],
      newShift: row[7],
      approvedBy: row[8],
      reason: row[9]
    });
  }

  const page = matched.slice(offset, offset + limit);

  return {
    logs: page,
    total: matched.length,
    offset: offset,
    limit: limit,
    hasMore: offset + page.length < matched.length,
    supervisors: Object.keys(supervisors).sort(),
    syncState: readAppSyncState_()
  };
}

function exportAuditLog() {
  verifyUser('Admin');
  const sheet = SS.getSheetByName(AUDIT_SHEET);
  const data = sheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  let csv = 'Timestamp,Action,Requested By,Emp Code,Employee Name,Date Affected,Old Shift,New Shift,Approved/Rejected By,Reason\n';
  for (let i = 1; i < data.length; i++) {
    if (!data[i][0]) continue;
    const row = data[i].map((cell, idx) => {
      if (cell instanceof Date) return idx === 0 ? Utilities.formatDate(cell, tz, 'dd-MMM-yy HH:mm') : Utilities.formatDate(cell, tz, 'dd-MMM-yy');
      return '"' + (cell || '').toString().replace(/"/g, '""') + '"';
    });
    csv += row.join(',') + '\n';
  }
  return csv;
}

// ============ SUPERVISOR TAB (Supervisor sheet, columns A..K) ============
// Shows the Supervisor sheet as a table: first column is the date and every
// later column is one supervisor name taken from the sheet header row.
// The visible range is controlled by SUPERVISOR_SHEET_FIRST_COLUMN and
// SUPERVISOR_SHEET_LAST_COLUMN at the top of this file.
function getSupervisorRoster() {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const tz = Session.getScriptTimeZone();
  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const currentMonthKey = todayIso.slice(0, 7);
  const monthStartIso = currentMonthKey + '-01';
  const lastIndex = SUPERVISOR_SHEET_LAST_COLUMN - 1;
  const warnings = [];

  const rangeLabel = 'columns ' + SUPERVISOR_SHEET_FIRST_COLUMN + ' to ' + SUPERVISOR_SHEET_LAST_COLUMN;

  const sheet = SS.getSheetByName(SUPERVISOR_SHEET);
  if (!sheet) {
    return {
      success: true, columns: [], rows: [], warnings: ['Supervisor sheet not found.'],
      user: user, rangeLabel: rangeLabel, todayIso: todayIso
    };
  }

  const data = sheet.getDataRange().getValues();

  let headerRow = -1;
  for (let r = 0; r < Math.min(data.length, 20); r++) {
    const cellA = (data[r][0] || '').toString().toLowerCase().trim();
    const cellB = (data[r][1] || '').toString().toLowerCase().trim();
    if (cellA === 'day' || cellB === 'date') { headerRow = r; break; }
  }

  if (headerRow === -1) {
    return {
      success: true, columns: [], rows: [],
      warnings: ['Header row not found in the Supervisor sheet. Expected "Day" in column A or "Date" in column B.'],
      user: user, rangeLabel: rangeLabel, todayIso: todayIso, syncState: readAppSyncState_()
    };
  }

  const headers = data[headerRow];

  // Column A holds the day and column B holds the date, so supervisor names
  // start at column C and stop at the configured last column.
  const columns = [];
  for (let c = 2; c <= lastIndex && c < headers.length; c++) {
    const name = (headers[c] || '').toString().trim();
    if (!name) continue;
    if (/^\d+$/.test(name)) continue;
    columns.push({ index: c, name: name, columnLetter: String.fromCharCode(65 + c) });
  }

  if (columns.length === 0) {
    warnings.push('No supervisor names were found between columns C and ' +
      String.fromCharCode(65 + lastIndex) + ' of the Supervisor sheet header row.');
  }

  const rows = [];
  for (let r = headerRow + 1; r < data.length; r++) {
    const dateCell = data[r][1];
    if (!(dateCell instanceof Date)) continue;

    const iso = Utilities.formatDate(dateCell, tz, 'yyyy-MM-dd');
    if (iso < monthStartIso) continue;
    if (ROSTER_CURRENT_MONTH_ONLY && iso.slice(0, 7) !== currentMonthKey) continue;

    rows.push({
      dateIso: iso,
      dateDisplay: Utilities.formatDate(dateCell, tz, 'dd-MMM'),
      day: (data[r][0] || '').toString().trim(),
      values: columns.map(function (column) {
        return (data[r][column.index] || '').toString().trim();
      })
    });
  }

  if (rows.length === 0) {
    warnings.push(ROSTER_CURRENT_MONTH_ONLY
      ? 'No Supervisor sheet dates found for the current month.'
      : 'No Supervisor sheet dates found from the current month onward.');
  }

  return {
    success: true,
    columns: columns,
    rows: rows,
    warnings: warnings,
    user: user,
    todayIso: todayIso,
    monthLabel: Utilities.formatDate(new Date(), tz, 'MMMM yyyy'),
    rangeLabel: rangeLabel,
    syncState: readAppSyncState_()
  };
}

// Build a name-to-active map for people in @ALL. The Next Day Roster's
// employee rows already include Active employees only; this map also prevents
// a resigned/inactive person from remaining in the separate Supervisor block.
// Unmatched legacy names are left alone to preserve existing sheet-only entries.
function getRosterNameActiveMap_(allData) {
  const statusByName = {};
  for (let i = 1; i < (allData || []).length; i++) {
    const row = allData[i];
    const nameKey = normalizeIdentity_(row[1]);
    if (!row[0] || !nameKey) continue;
    const isActive = (row[6] || '').toString().trim().toLowerCase() === 'active';
    if (isActive) statusByName[nameKey] = true;
    else if (!Object.prototype.hasOwnProperty.call(statusByName, nameKey)) statusByName[nameKey] = false;
  }
  return statusByName;
}

// ============ NEXT DAY ROSTER ============
function getNextDayRoster() {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager', 'Agent', 'Viewer']);
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const tomorrow = new Date(today); tomorrow.setDate(today.getDate() + 1);
  const dayAfter = new Date(today); dayAfter.setDate(today.getDate() + 2);
  const tomorrowIso = Utilities.formatDate(tomorrow, tz, 'yyyy-MM-dd');
  const dayAfterIso = Utilities.formatDate(dayAfter, tz, 'yyyy-MM-dd');
  const tomorrowDisplay = Utilities.formatDate(tomorrow, tz, 'dd-MMM');
  const dayAfterDisplay = Utilities.formatDate(dayAfter, tz, 'dd-MMM');

  const allData = getAllSheetValues_();
  const headers = allData[0];
  const rosterNameActiveMap = getRosterNameActiveMap_(allData);
  let tomorrowCol = -1, dayAfterCol = -1;
  for (let c = 10; c < headers.length; c++) {
    const iso = normalizeRequestDateIso_(headers[c], tz);
    if (iso === tomorrowIso) tomorrowCol = c;
    if (iso === dayAfterIso) dayAfterCol = c;
  }
  const warnings = [];
  if (tomorrowCol === -1) warnings.push('Tomorrow (' + tomorrowIso + ') not found in @ALL sheet');
  if (dayAfterCol === -1) warnings.push('Day after (' + dayAfterIso + ') not found in @ALL sheet');

  const BU_MAPPING = {
    'A_Payment': 'Payment',
    'B_EPC': 'EPC',
    'D_Trading/CP': 'Trading',
    'D_Sales Doc Activity': 'Trading',
    'F_Unimact_Bill_Verification': 'Unimact',
    'F_Unimact_GRN': 'Unimact',
    'F_Unimact_IDPMS': 'Unimact',
    'G_NAB & OOMS': 'NAB & OOMS',
    'H_VOLO/IOCL': 'NAB & OOMS',
    'H_Zettown': 'Zettown',
    'J_BRS': 'Zettown',
    'E_T&E': 'T&E',
    'I_Recon': 'Recon'
  };
  const HIDDEN_BUS = ['Client Site'];
  const normalize = str => (str || '').toString().toLowerCase().replace(/\s+/g, '').trim();
  const operationalBUs = getOperationalBUGroups_(user);
  const userBUsNorm = operationalBUs.map(normalize);

  const agents = [];
  for (let i = 1; i < allData.length; i++) {
    const row = allData[i];
    if (!row[0]) continue;
    if ((row[6] || '').toString().trim().toLowerCase() !== 'active') continue;
    const bu = (row[4] || '').toString().trim();
    // Keep the existing Admin/Supervisor hidden-section rule, but never hide an
    // Agent's own row from that Agent.
    if (HIDDEN_BUS.includes(bu) && user.role !== 'Agent') continue;
    const displaySection = BU_MAPPING[bu] || bu;
    const buNorm = normalize(bu);
    if (user.role === 'Agent') {
      if (!isOwnAgentRow_(row, user)) continue;
    } else if (user.role === 'Supervisor') {
      if (!userBUsNorm.includes('all') && !userBUsNorm.includes(buNorm)) continue;
    }
    if (user.role === 'Agent') {
      // Do not return BU or supervisor data to Agent sessions.
      agents.push({
        empCode: row[0],
        name: row[1],
        section: 'My Roster',
        tomorrow: tomorrowCol > -1 ? (row[tomorrowCol] || '') : '',
        dayAfter: dayAfterCol > -1 ? (row[dayAfterCol] || '') : ''
      });
    } else {
      // Preserve the existing Admin/Supervisor next-day response.
      agents.push({
        empCode: row[0], name: row[1], bu: bu, section: displaySection,
        supervisor: row[3],
        tomorrow: tomorrowCol > -1 ? (row[tomorrowCol] || '') : '',
        dayAfter: dayAfterCol > -1 ? (row[dayAfterCol] || '') : ''
      });
    }
  }

  const supervisors = [];
  // Agent next-day access is completely independent of the Supervisor sheet.
  if (user.role !== 'Agent') {
    try {
      const supSheet = SS.getSheetByName(SUPERVISOR_SHEET);
    if (supSheet) {
      const supData = supSheet.getDataRange().getValues();
      let headerRow = -1;
      for (let r = 0; r < Math.min(supData.length, 20); r++) {
        const cellA = (supData[r][0] || '').toString().toLowerCase().trim();
        const cellB = (supData[r][1] || '').toString().toLowerCase().trim();
        if (cellA === 'day' || cellB === 'date') { headerRow = r; break; }
      }
      if (headerRow > -1) {
        const supHeaders = supData[headerRow];
        let tomorrowRowIdx = -1, dayAfterRowIdx = -1;
        for (let r = headerRow + 1; r < supData.length; r++) {
          const dateCell = supData[r][1];
          if (dateCell instanceof Date) {
            const iso = Utilities.formatDate(dateCell, tz, 'yyyy-MM-dd');
            if (iso === tomorrowIso) tomorrowRowIdx = r;
            if (iso === dayAfterIso) dayAfterRowIdx = r;
          }
        }
        // Lock this block to the same configured range as the Supervisor tab:
        // names start at column C (A = day, B = date) and stop at
        // SUPERVISOR_SHEET_LAST_COLUMN, so nothing beyond the locked range
        // (currently column K) can appear here. Widen that constant at the
        // top of this file to include more columns in the future.
        const maxCol = Math.min(SUPERVISOR_SHEET_LAST_COLUMN, supHeaders.length);
        for (let c = 2; c < maxCol; c++) {
          const supName = (supHeaders[c] || '').toString().trim();
          if (!supName || /^\d+$/.test(supName)) continue;
          const rosterNameKey = normalizeIdentity_(supName);
          if (Object.prototype.hasOwnProperty.call(rosterNameActiveMap, rosterNameKey) &&
              rosterNameActiveMap[rosterNameKey] === false) continue;
          supervisors.push({
            name: supName,
            tomorrow: tomorrowRowIdx > -1 ? (supData[tomorrowRowIdx][c] || '') : '',
            dayAfter: dayAfterRowIdx > -1 ? (supData[dayAfterRowIdx][c] || '') : ''
          });
        }
      }
    }
    } catch (e) {
      warnings.push('Error reading Supervisor sheet: ' + e.message);
    }
  }

  if (user.role === 'Agent' && agents.length === 0) {
    warnings.push(
      'Your login is registered, but your active @ALL row could not be loaded. ' +
      'Ask an Admin to check your signed-in email against @ALL column C.'
    );
  }

  let visibleSupervisors = user.role === 'Agent' ? [] : supervisors;
  if (user.role === 'Supervisor') {
    const allowedNames = getSupervisorNamesForBUs_(getOperationalBUGroups_(user))
      .map(normalizeIdentity_);
    visibleSupervisors = supervisors.filter(function (supervisor) {
      return allowedNames.indexOf(normalizeIdentity_(supervisor.name)) > -1;
    });
  }

  return {
    agents: agents,
    supervisors: visibleSupervisors,
    tomorrowDisplay: tomorrowDisplay, dayAfterDisplay: dayAfterDisplay,
    tomorrowIso: tomorrowIso, dayAfterIso: dayAfterIso,
    warnings: warnings, user: user, syncState: readAppSyncState_()
  };
}

// ============ UPLOAD ROSTER: GET AGENTS FOR MATCHING ============
// Admins, Supervisors, and Managers may upload within their configured BU scope.
function getAgentsForUpload() {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const data = getAllSheetValues_();
  const headers = data[0];
  const tz = Session.getScriptTimeZone();

  const dateColumns = [];
  for (let i = 10; i < headers.length; i++) {
    const iso = normalizeRequestDateIso_(headers[i], tz);
    if (iso) {
      const parts = iso.split('-');
      const dObj = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]), 12, 0, 0);
      dateColumns.push({
        iso: iso,
        display: Utilities.formatDate(dObj, tz, 'dd-MMM-yy')
      });
    }
  }

  const normalize = str => (str || '').toString().toLowerCase().replace(/\s+/g, '').trim();
  const operationalBUs = getOperationalBUGroups_(user);
  const userBUsNorm = operationalBUs.map(normalize);
  const agents = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    if ((row[6] || '').toString().trim().toLowerCase() !== 'active') continue;
    const bu = (row[4] || '').toString().trim();
    const buNorm = normalize(bu);
    if (!userHasRole_(user, 'Admin') &&
        (userHasRole_(user, 'Supervisor') || userHasRole_(user, 'Manager')) &&
        !userBUsNorm.includes('all') && !userBUsNorm.includes(buNorm)) continue;
    agents.push({ empCode: row[0], name: row[1], bu: bu });
  }

  const todayIso = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  return { agents: agents, dates: dateColumns, todayIso: todayIso, user: user };
}

// ============ UPLOAD SHEET COLUMNS ============
// Adds the two workflow columns used by the upload approval flow when they are
// missing: column J stores the uploader email, column K stores the rejection remarks.
// Existing sheets are upgraded automatically, so no manual setup step is needed.
function ensurePendingUploadColumns_(sheet) {
  if (!sheet) return;
  const neededColumns = PENDING_UPLOAD_COL.REJECTION_REMARKS;
  if (sheet.getMaxColumns() < neededColumns) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), neededColumns - sheet.getMaxColumns());
  }
  if (!(sheet.getRange(1, PENDING_UPLOAD_COL.UPLOADER_EMAIL).getValue() || '').toString().trim()) {
    sheet.getRange(1, PENDING_UPLOAD_COL.UPLOADER_EMAIL).setValue(PENDING_UPLOAD_EMAIL_HEADER);
  }
  if (!(sheet.getRange(1, PENDING_UPLOAD_COL.REJECTION_REMARKS).getValue() || '').toString().trim()) {
    sheet.getRange(1, PENDING_UPLOAD_COL.REJECTION_REMARKS).setValue(PENDING_UPLOAD_REMARKS_HEADER);
  }
}

// ============ SUBMIT ROSTER UPLOAD ============
function submitRosterUpload(uploadData) {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const sheet = SS.getSheetByName(PENDING_UPLOADS_SHEET);
  ensurePendingUploadColumns_(sheet);
  const employeeIndex = getEmployeeIndex_();

  const now = new Date();
  const batchId = 'BATCH-' + now.getTime() + '-' + Utilities.getUuid().slice(0, 8);
  const rows = [];
  const unauthorized = [];
  const changes = uploadData && uploadData.changes ? uploadData.changes : [];

  changes.forEach(function (change) {
    const employee = employeeIndex[normalizeIdentity_(change.empCode)];
    if (!employee || (employee.status || '').toLowerCase() !== 'active') {
      unauthorized.push((change.empCode || '') + ': employee not found/active');
      return;
    }
    if (!userHasRole_(user, 'Admin') && !supervisorCanAccessBU_(user, employee.bu)) {
      unauthorized.push(employee.empCode + ': BU access denied');
      return;
    }

    rows.push([
      batchId,
      now,
      user.name,
      employee.bu,
      employee.empCode,
      employee.name,
      change.date,
      change.newShift,
      'Pending',
      user.email
    ]);
  });

  if (unauthorized.length > 0) {
    return {
      success: false,
      message: 'Upload rejected because one or more changes are outside your BU access.',
      errors: unauthorized
    };
  }
  if (rows.length === 0) return { success: false, message: 'No valid changes to submit' };

  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

  // Supervisor/Manager uploads are submitted as pending batches; notification and
  // approval remain Admin-only, preserving the existing upload workflow.
  const emailError = sendAdminRosterUploadEmail_(batchId, user, rows);
  return withAppEvent_(
    {
      success: true,
      batchId: batchId,
      count: rows.length,
      emailWarning: emailError
        ? 'Upload was saved, but Admin notification email failed: ' + emailError
        : ''
    },
    'roster-upload-submitted',
    ['uploads']
  );
}

// ============ GET UPLOAD BATCHES ============
function getUploadBatches() {
  const user = verifyAllowedRoles_(['Admin', 'Supervisor', 'Manager']);
  const sheet = SS.getSheetByName(PENDING_UPLOADS_SHEET);
  ensurePendingUploadColumns_(sheet);
  const data = sheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();

  const normalize = str => (str || '').toString().toLowerCase().replace(/\s+/g, '').trim();
  const userNameNorm = normalize(user.name);

  const batches = {};
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;

    if (!userHasRole_(user, 'Admin')) {
      const uploaderEmail = normalizeIdentity_(r[9]);
      const ownUpload = uploaderEmail
        ? uploaderEmail === normalizeIdentity_(user.email)
        : normalize(r[2]) === userNameNorm;
      if (!ownUpload) continue;
    }

    const batchId = r[0];
    if (!batches[batchId]) {
      batches[batchId] = {
        batchId: batchId,
        uploadTime: r[1] ? Utilities.formatDate(new Date(r[1]), tz, 'dd-MMM-yy HH:mm') : '',
        uploadTimeRaw: r[1] ? new Date(r[1]).getTime() : 0,
        supervisor: r[2],
        bu: r[3],
        changes: [],
        uploaderEmail: (r[9] || '').toString().trim(),
        rejectionRemarks: [],
        pending: 0, approved: 0, rejected: 0
      };
    }

    const rowRemarks = (r[PENDING_UPLOAD_COL.REJECTION_REMARKS - 1] || '').toString().trim();

    batches[batchId].changes.push({
      rowIndex: i + 1,
      empCode: r[4],
      empName: r[5],
      date: r[6] instanceof Date ? Utilities.formatDate(r[6], tz, 'yyyy-MM-dd') : r[6],
      newShift: r[7],
      status: r[8],
      remarks: rowRemarks
    });

    // Collect the distinct rejection reasons so both the Admin view and the
    // uploader's "My Recent Uploads" table can show why a batch was rejected.
    if (rowRemarks && batches[batchId].rejectionRemarks.indexOf(rowRemarks) === -1) {
      batches[batchId].rejectionRemarks.push(rowRemarks);
    }

    if (r[8] === 'Pending') batches[batchId].pending++;
    else if (r[8] === 'Approved') batches[batchId].approved++;
    else if (r[8] === 'Rejected') batches[batchId].rejected++;
  }

  const batchList = Object.keys(batches).map(function (k) {
    const b = batches[k];
    b.total = b.changes.length;
    if (b.pending === b.total) b.overallStatus = 'Pending';
    else if (b.approved === b.total) b.overallStatus = 'Approved';
    else if (b.rejected === b.total) b.overallStatus = 'Rejected';
    else b.overallStatus = 'Partial';
    b.rejectionRemarksText = b.rejectionRemarks.join(' | ');
    return b;
  });

  batchList.sort((a, b) => b.uploadTimeRaw - a.uploadTimeRaw);
  return { batches: batchList, user: user, syncState: readAppSyncState_() };
}

// Find a date column in @ALL or create one at the correct chronological
// position. Dates are normalized to ISO before lookup, so Dates, ISO strings,
// and day-first text headers all resolve consistently.
function getOrCreateRosterDateColumn_(allSheet, targetDateIso, tz, dateColumnCache) {
  const columnCache = dateColumnCache || {};
  if (columnCache[targetDateIso]) return columnCache[targetDateIso];
  const dateMatch = (targetDateIso || '').toString().match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!dateMatch) return -1;

  const year = Number(dateMatch[1]);
  const month = Number(dateMatch[2]);
  const day = Number(dateMatch[3]);
  const dateObj = new Date(year, month - 1, day, 12, 0, 0);
  if (Utilities.formatDate(dateObj, tz, 'yyyy-MM-dd') !== targetDateIso) return -1;

  const lastColumn = Math.max(allSheet.getLastColumn(), 10);
  const headers = allSheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  let lastDateColumn = 10; // A:J are fixed fields; date columns begin in K.
  let insertBeforeColumn = 0;

  for (let column = 11; column <= lastColumn; column++) {
    const headerIso = normalizeRequestDateIso_(headers[column - 1], tz);
    if (!headerIso) continue;
    if (headerIso === targetDateIso) {
      columnCache[targetDateIso] = column;
      return column;
    }
    if (headerIso > targetDateIso && (!insertBeforeColumn || column < insertBeforeColumn)) {
      insertBeforeColumn = column;
    }
    if (column > lastDateColumn) lastDateColumn = column;
  }

  let newColumn;
  if (insertBeforeColumn) {
    allSheet.insertColumnBefore(insertBeforeColumn);
    newColumn = insertBeforeColumn;
  } else {
    const insertAfter = Math.max(lastDateColumn, 10);
    if (insertAfter >= allSheet.getMaxColumns()) {
      allSheet.insertColumnAfter(allSheet.getMaxColumns());
    } else {
      allSheet.insertColumnAfter(insertAfter);
    }
    newColumn = insertAfter + 1;
  }

  // Keep cached indices valid if an earlier date was inserted before them.
  Object.keys(columnCache).forEach(function (cachedDate) {
    if (columnCache[cachedDate] >= newColumn) columnCache[cachedDate]++;
  });
  allSheet.getRange(1, newColumn).setValue(dateObj);
  allSheet.getRange(1, newColumn).setNumberFormat('dd-mmm-yy');
  columnCache[targetDateIso] = newColumn;
  return newColumn;
}

// ============ PROCESS UPLOAD BATCH (Approve/Reject entire batch) ============
function processUploadBatch(batchId, action, remarks) {
  const user = verifyUser('Admin');
  if (action !== 'Approve' && action !== 'Reject') {
    return { success: false, message: 'Invalid upload action.' };
  }

  // A rejection must always carry a written reason. The browser also keeps the Reject
  // button disabled until remarks are typed, but the rule is repeated here so it holds
  // even if the request reaches the server directly.
  const rejectionRemarks = (remarks === null || remarks === undefined ? '' : remarks).toString().trim();
  if (action === 'Reject') {
    if (!rejectionRemarks) {
      return {
        success: false,
        message: 'Rejection remarks are required. Please write the reason for rejecting this upload request.'
      };
    }
    if (rejectionRemarks.length > UPLOAD_REJECTION_REMARKS_MAX) {
      return {
        success: false,
        message: 'Rejection remarks must be ' + UPLOAD_REJECTION_REMARKS_MAX + ' characters or fewer.'
      };
    }
  }

  const sheet = SS.getSheetByName(PENDING_UPLOADS_SHEET);
  ensurePendingUploadColumns_(sheet);
  const data = sheet.getDataRange().getValues();
  const allSheet = SS.getSheetByName(ALL_SHEET);
  const allData = allSheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();
  const employeeRows = {};
  for (let r = 1; r < allData.length; r++) {
    const code = normalizeIdentity_(allData[r][0]);
    if (code && !Object.prototype.hasOwnProperty.call(employeeRows, code)) {
      employeeRows[code] = r + 1;
    }
  }

  const results = { processed: 0, success: 0, failed: 0, failedItems: [] };
  const dateColumnCache = {};
  const rejectedChanges = [];
  let uploaderName = '';
  let uploaderEmail = '';

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] !== batchId || data[i][8] !== 'Pending') continue;
    results.processed++;

    // The uploader is the person the rejection email must reach.
    if (!uploaderName) uploaderName = (data[i][2] || '').toString().trim();
    if (!uploaderEmail) uploaderEmail = (data[i][9] || '').toString().trim();

    const empCode = (data[i][4] || '').toString().trim();
    const reqDate = data[i][6];
    const newShift = (data[i][7] || '').toString().trim();
    const rowLabel = empCode + ' / ' + (reqDate || '(no date)');

    if (action === 'Approve') {
      const targetDateStr = normalizeRequestDateIso_(reqDate, tz);
      const empRow = employeeRows[normalizeIdentity_(empCode)];
      let reason = '';

      if (!targetDateStr) reason = 'date could not be normalized';
      else if (!empRow) reason = 'employee not found in @ALL';
      else if (!newShift) reason = 'shift value is blank';

      if (!reason) {
        try {
          const dateColumn = getOrCreateRosterDateColumn_(allSheet, targetDateStr, tz, dateColumnCache);
          if (dateColumn < 1) {
            reason = 'date column could not be created';
          } else {
            allSheet.getRange(empRow, dateColumn).setValue(newShift);
          }
        } catch (err) {
          reason = (err && err.message) ? err.message : 'sheet write failed';
        }
      }

      if (reason) {
        results.failed++;
        if (results.failedItems.length < 10) results.failedItems.push(rowLabel + ': ' + reason);
        // Keep failed rows Pending so an Admin can retry after correcting the issue.
        continue;
      }
    }

    try {
      sheet.getRange(i + 1, PENDING_UPLOAD_COL.STATUS)
        .setValue(action === 'Approve' ? 'Approved' : 'Rejected');

      if (action === 'Reject') {
        // Column K keeps the reason next to the row it belongs to.
        sheet.getRange(i + 1, PENDING_UPLOAD_COL.REJECTION_REMARKS).setValue(rejectionRemarks);
        rejectedChanges.push({
          empCode: empCode,
          empName: (data[i][5] || '').toString().trim(),
          bu: (data[i][3] || '').toString().trim(),
          date: normalizeRequestDateIso_(reqDate, tz) || (reqDate || '').toString(),
          newShift: newShift
        });
      }

      results.success++;
    } catch (err) {
      results.failed++;
      if (results.failedItems.length < 10) {
        results.failedItems.push(rowLabel + ': could not update PendingUploads status');
      }
    }
  }

  if (action === 'Approve') invalidateAllSheetCache_();

  // Tell the person who uploaded the roster why it was rejected.
  let emailWarning = '';
  let emailSentTo = '';
  if (action === 'Reject' && results.success > 0) {
    const notified = sendRosterUploadRejectionEmail_(
      batchId,
      uploaderName,
      uploaderEmail,
      rejectionRemarks,
      rejectedChanges,
      user.name
    );
    emailSentTo = notified.sentTo;
    emailWarning = notified.error;
  }

  let message;
  const actionPastTense = action === 'Approve' ? 'approved' : 'rejected';
  if (results.processed === 0) {
    message = 'No pending rows found in this batch.';
  } else if (results.failed > 0) {
    message = results.success + ' ' + actionPastTense + '; ' + results.failed +
      ' failed and remain Pending.' +
      (results.failedItems.length ? ' Check: ' + results.failedItems.slice(0, 3).join('; ') : '');
  } else {
    message = results.success + ' ' + actionPastTense + ' successfully.';
  }

  if (action === 'Reject' && results.success > 0) {
    if (emailSentTo) {
      message += ' Rejection remarks emailed to ' + emailSentTo + '.';
    } else if (emailWarning) {
      message += ' Remarks were saved, but the email could not be sent.';
    }
  }

  const response = {
    // The operation completed even when some rows failed; publish the change
    // event so users refresh, and let failedCount communicate partial failure.
    success: true,
    allSucceeded: results.failed === 0,
    approvedOrRejected: results.success,
    failedCount: results.failed,
    failedItems: results.failedItems,
    message: message,
    rejectionRemarks: action === 'Reject' ? rejectionRemarks : '',
    emailSentTo: emailSentTo,
    emailWarning: emailWarning
  };

  return withAppEvent_(
    response,
    'upload-batch-' + action.toLowerCase(),
    action === 'Approve' ? ['uploads', 'agents', 'roster'] : ['uploads']
  );
}

// ============ PROCESS INDIVIDUAL UPLOAD ROW ============
function processUploadRow(rowIndex, action, remarks) {
  const user = verifyUser('Admin');
  if (action !== 'Approve' && action !== 'Reject') {
    return { success: false, message: 'Invalid upload action.' };
  }

  // Same compulsory-remarks rule as the batch action.
  const rejectionRemarks = (remarks === null || remarks === undefined ? '' : remarks).toString().trim();
  if (action === 'Reject') {
    if (!rejectionRemarks) {
      return {
        success: false,
        message: 'Rejection remarks are required. Please write the reason for rejecting this upload request.'
      };
    }
    if (rejectionRemarks.length > UPLOAD_REJECTION_REMARKS_MAX) {
      return {
        success: false,
        message: 'Rejection remarks must be ' + UPLOAD_REJECTION_REMARKS_MAX + ' characters or fewer.'
      };
    }
  }

  const sheet = SS.getSheetByName(PENDING_UPLOADS_SHEET);
  ensurePendingUploadColumns_(sheet);
  const data = sheet.getDataRange().getValues();
  const allSheet = SS.getSheetByName(ALL_SHEET);
  const allData = allSheet.getDataRange().getValues();
  const tz = Session.getScriptTimeZone();

  if (rowIndex < 2 || rowIndex > data.length) return { success: false, message: 'Invalid row' };
  const row = data[rowIndex - 1];
  if (row[8] !== 'Pending') return { success: false, message: 'Already processed' };

  if (action === 'Approve') {
    const empCode = (row[4] || '').toString().trim();
    const targetDateStr = normalizeRequestDateIso_(row[6], tz);
    const newShift = (row[7] || '').toString().trim();
    const wantedCode = normalizeIdentity_(empCode);
    let employeeRow = -1;

    for (let r = 1; r < allData.length; r++) {
      if (normalizeIdentity_(allData[r][0]) === wantedCode) {
        employeeRow = r + 1;
        break;
      }
    }

    if (!targetDateStr) return { success: false, message: 'Upload date could not be normalized.' };
    if (employeeRow === -1) return { success: false, message: 'Employee not found in @ALL.' };
    if (!newShift) return { success: false, message: 'Shift value is blank.' };

    try {
      const dateColumn = getOrCreateRosterDateColumn_(allSheet, targetDateStr, tz);
      if (dateColumn < 1) return { success: false, message: 'Could not find or create the date column.' };
      allSheet.getRange(employeeRow, dateColumn).setValue(newShift);
    } catch (err) {
      return { success: false, message: (err && err.message) ? err.message : 'Could not write the roster cell.' };
    }

    invalidateAllSheetCache_();
  }

  sheet.getRange(rowIndex, PENDING_UPLOAD_COL.STATUS)
    .setValue(action === 'Approve' ? 'Approved' : 'Rejected');

  let message = action === 'Approve' ? 'Roster cell updated and approved.' : 'Upload row rejected.';
  let emailWarning = '';
  let emailSentTo = '';

  if (action === 'Reject') {
    sheet.getRange(rowIndex, PENDING_UPLOAD_COL.REJECTION_REMARKS).setValue(rejectionRemarks);
    const notified = sendRosterUploadRejectionEmail_(
      (row[0] || '').toString().trim(),
      (row[2] || '').toString().trim(),
      (row[9] || '').toString().trim(),
      rejectionRemarks,
      [{
        empCode: (row[4] || '').toString().trim(),
        empName: (row[5] || '').toString().trim(),
        bu: (row[3] || '').toString().trim(),
        date: normalizeRequestDateIso_(row[6], tz) || (row[6] || '').toString(),
        newShift: (row[7] || '').toString().trim()
      }],
      user.name
    );
    emailSentTo = notified.sentTo;
    emailWarning = notified.error;
    if (emailSentTo) message += ' Rejection remarks emailed to ' + emailSentTo + '.';
  }

  return withAppEvent_(
    {
      success: true,
      message: message,
      rejectionRemarks: action === 'Reject' ? rejectionRemarks : '',
      emailSentTo: emailSentTo,
      emailWarning: emailWarning
    },
    'upload-row-' + action.toLowerCase(),
    action === 'Approve' ? ['uploads', 'agents', 'roster'] : ['uploads']
  );
}

// ============ DELETE UPLOAD BATCH ============
function deleteUploadBatch(batchId) {
  verifyUser('Admin');
  const sheet = SS.getSheetByName(PENDING_UPLOADS_SHEET);
  const data = sheet.getDataRange().getValues();
  const rowsToDelete = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === batchId) rowsToDelete.push(i + 1);
  }
  rowsToDelete.sort((a, b) => b - a).forEach(r => sheet.deleteRow(r));
  const response = { success: true, message: '' + rowsToDelete.length + ' row(s) deleted' };
  return rowsToDelete.length > 0
    ? withAppEvent_(response, 'upload-batch-deleted', ['uploads'])
    : response;
}

