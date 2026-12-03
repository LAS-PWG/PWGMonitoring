/**
 * SiteTrack Pro — Google Apps Script Web App Database Bridge (Code.gs)
 * API Version: 3.0.0 (Clean ID-Referenced Schema + Safe Data-Preserving Migration)
 *
 * Target Spreadsheet ID (preserved): 1HNmAdZe7POIzIm9mCUPxQJL7p9BoBZEO1hXq6PZNs5M
 *
 * Clean V3 8-Worksheet Schema (ID-referenced; legacy MainProjectCode / SubProjectCode retired):
 *   1. Sites             (A:E — 5 cols)  PK: SiteCode (Col A)
 *   2. ProjectTypes      (A:E — 5 cols)  PK: TypeCode (Col A)
 *   3. Projects          (A:K — 11 cols) PK: ProjectID (Col A)
 *   4. SubProjects       (A:H — 8 cols)  PK: SubProjectID (Col A) -> ProjectID
 *   5. Contractors       (A:G — 7 cols)  PK: ContractorCode (Col A)
 *   6. ContractsTCP      (A:U — 21 cols) PK: ContractID (Col A) -> ProjectID, SubProjectID
 *   7. ContractPayments  (A:V — 22 cols) PK: PaymentID (Col A) -> ContractID, ProjectID, SubProjectID
 *   8. UserAccounts      (A:K — 11 cols) PK: UserID (Col A)
 *
 * Zero-Data-Loss Guarantees:
 *   - All reads return actual Row 1 headers so the frontend parses by column name.
 *   - All writes (appendRow, appendRows, updateRow) align incoming records to the
 *     actual live Row 1 headers of each worksheet, preventing column shifts even on
 *     un-migrated populated sheets.
 *   - migrateSchema safely remaps every populated row by header name (with alias &
 *     ProjectID backfill support), drops only retired legacy code columns
 *     (MainProjectCode, SubProjectCode), preserves all kept/renamed columns and any
 *     custom trailing columns intact, and refreshes headers atomically under LockService.
 *
 * Supported GET actions:
 *   - healthCheck     : Verifies spreadsheet ID, worksheets, server timestamp & API version
 *   - ping            : Backward-compatible alias of healthCheck
 *   - inspectAndLoad  : Returns verified metadata + all 8 worksheet tables (no auto-seeding)
 *   - verifyRecord    : Checks if a primary key exists in a worksheet (used for timeout commit checks)
 *
 * Supported POST actions (serialized via LockService + SpreadsheetApp.flush()):
 *   - initializeSchema: Creates missing tabs/headers (optional starter seed for empty lookup tabs)
 *   - migrateSchema   : Safely migrates populated tabs from legacy code columns to V3 ID schema
 *   - appendRow       : Appends a validated row with header-name alignment & duplicate PK blocking
 *   - appendRows      : Atomically pre-validates and appends multiple rows across sheets
 *   - updateRow       : Updates an existing row verified by primary key with header-name alignment
 *   - deleteRow       : Deletes an existing row verified by primary key
 *
 * Deployment Instructions:
 *   1. Open your Google Sheet -> Extensions -> Apps Script.
 *   2. Paste this entire file into Code.gs and Save.
 *   3. Click Deploy -> Manage deployments -> Edit (pencil) -> Version: New version -> Deploy.
 *      (Or Deploy -> New deployment -> Web app -> Execute as: "Me" | Who has access: "Anyone".)
 *   4. Copy the Web App URL (https://script.google.com/macros/s/.../exec) into SiteTrack Pro.
 */

var API_VERSION = '3.0.0';
var DEFAULT_SPREADSHEET_ID = '1HNmAdZe7POIzIm9mCUPxQJL7p9BoBZEO1hXq6PZNs5M';

var REQUIRED_SHEETS = [
  'Sites',
  'ProjectTypes',
  'Projects',
  'SubProjects',
  'Contractors',
  'ContractsTCP',
  'ContractPayments',
  'UserAccounts',
];

var SHEET_HEADERS = {
  Sites: ['SiteCode', 'SiteName', 'Developer', 'Location', 'CreatedAt'],
  ProjectTypes: ['TypeCode', 'TypeName', 'Description', 'Active', 'CreatedAt'],
  Projects: [
    'ProjectID',
    'ProjectName',
    'SiteCode',
    'SiteName',
    'Developer',
    'TypeCode',
    'TypeName',
    'UnitIdentifier',
    'Status',
    'CreatedAt',
    'UpdatedAt',
  ],
  SubProjects: [
    'SubProjectID',
    'ProjectID',
    'SubProjectName',
    'Status',
    'Progress',
    'TargetDate',
    'Remarks',
    'UpdatedAt',
  ],
  Contractors: [
    'ContractorCode',
    'ContractorName',
    'Specialty',
    'ContactPerson',
    'ContactInfo',
    'Active',
    'CreatedAt',
  ],
  ContractsTCP: [
    'ContractID',
    'TCPID',
    'ParentContractID',
    'ProjectID',
    'SubProjectID',
    'SubProjectName',
    'TCPType',
    'TCPAmount',
    'ContractorCode',
    'ContractorName',
    'ContractStatus',
    'AwardDate',
    'Remarks',
    'DPPercent',
    'ProgressBillingPercent',
    'RetentionPercent',
    'HasWithholdingTax',
    'WithholdingTaxPercent',
    'PaymentTermsNotes',
    'BIRTaxBreakdownJSON',
    'UpdatedAt',
  ],
  ContractPayments: [
    'PaymentID',
    'ContractID',
    'ProjectID',
    'SubProjectID',
    'ContractorCode',
    'ContractorName',
    'BillingType',
    'PaymentStatus',
    'RFPNumber',
    'RFPDate',
    'RFPAmount',
    'RFPPayee',
    'RetentionDeducted',
    'RFPRemarks',
    'CVNumber',
    'CVDate',
    'ChequeAmount',
    'WithheldAmount',
    'ReceiptType',
    'ReceiptNumber',
    'ReceiptDate',
    'UpdatedAt',
  ],
  UserAccounts: [
    'UserID',
    'FullName',
    'Email',
    'RoleTitle',
    'Department',
    'Phone',
    'Status',
    'BioNotes',
    'PermissionsJSON',
    'CreatedAt',
    'UpdatedAt',
  ],
};

// Columns explicitly retired in V3 (dropped cleanly during migrateSchema; all other columns persist)
var RETIRED_COLUMNS_BY_SHEET = {
  Projects: ['mainprojectcode'],
  SubProjects: ['mainprojectcode', 'subprojectcode'],
  ContractsTCP: ['mainprojectcode', 'subprojectcode'],
  ContractPayments: ['mainprojectcode', 'subprojectcode'],
};

// Header aliases (normalized lowercase -> canonical V3 header name) so renamed columns keep data
var HEADER_ALIASES = {
  projectid: 'ProjectID',
  project_id: 'ProjectID',
  projectname: 'ProjectName',
  project_name: 'ProjectName',
  subprojectid: 'SubProjectID',
  sub_project_id: 'SubProjectID',
  subprojectname: 'SubProjectName',
  sub_project_name: 'SubProjectName',
  contractid: 'ContractID',
  contract_id: 'ContractID',
  tcpid: 'TCPID',
  tcp_id: 'TCPID',
  parentcontractid: 'ParentContractID',
  parent_contract_id: 'ParentContractID',
  paymentid: 'PaymentID',
  payment_id: 'PaymentID',
  birtaxbreakdownjson: 'BIRTaxBreakdownJSON',
  bir_tax_breakdown_json: 'BIRTaxBreakdownJSON',
  userid: 'UserID',
  user_id: 'UserID',
};

function normHeaderKey(raw) {
  return String(raw || '')
    .replace(/^\uFEFF/, '')
    .trim()
    .toLowerCase();
}

function jsonResponse(payload) {
  return ContentService.createTextOutput(JSON.stringify(payload)).setMimeType(
    ContentService.MimeType.JSON
  );
}

function isValidSpreadsheetIdFormat(id) {
  return /^[a-zA-Z0-9_-]{15,80}$/.test(id);
}

function getSpreadsheet(requestedId) {
  var raw = (requestedId || '').toString().trim();
  var id = raw || DEFAULT_SPREADSHEET_ID;

  if (!isValidSpreadsheetIdFormat(id)) {
    throw new Error(
      'Invalid Spreadsheet ID format: "' +
        id +
        '". Expected a Google Sheets document ID.'
    );
  }

  var ss = null;
  try {
    ss = SpreadsheetApp.openById(id);
  } catch (err) {
    var active = SpreadsheetApp.getActiveSpreadsheet();
    if (active && active.getId() === id) {
      ss = active;
    } else {
      throw new Error(
        'Unable to open spreadsheet "' +
          id +
          '". Ensure the Apps Script owner has Editor access to this spreadsheet. Details: ' +
          (err && err.message ? err.message : String(err))
      );
    }
  }

  if (!ss || ss.getId() !== id) {
    throw new Error(
      'Spreadsheet ID mismatch: requested "' +
        id +
        '" but opened "' +
        (ss ? ss.getId() : 'none') +
        '".'
    );
  }

  return ss;
}

function normalizeCellValue(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(
      val,
      Session.getScriptTimeZone() || 'UTC',
      'yyyy-MM-dd'
    );
  }
  if (typeof val === 'boolean') {
    return val ? 'TRUE' : 'FALSE';
  }
  return String(val);
}

function buildHealthPayload(ss) {
  var existingSheets = [];
  var missingSheets = [];
  for (var i = 0; i < REQUIRED_SHEETS.length; i++) {
    var name = REQUIRED_SHEETS[i];
    if (ss.getSheetByName(name)) {
      existingSheets.push(name);
    } else {
      missingSheets.push(name);
    }
  }
  var nowIso = new Date().toISOString();
  return {
    spreadsheetId: ss.getId(),
    title: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    existingSheets: existingSheets,
    missingSheets: missingSheets,
    isSchemaReady: missingSheets.length === 0,
    serverTimestamp: nowIso,
    timestamp: nowIso,
    apiVersion: API_VERSION,
  };
}

function inspectSpreadsheetData(ss) {
  var existingSheets = [];
  var missingSheets = [];
  var tables = {};

  for (var i = 0; i < REQUIRED_SHEETS.length; i++) {
    var name = REQUIRED_SHEETS[i];
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      missingSheets.push(name);
      tables[name] = [];
      continue;
    }
    existingSheets.push(name);
    var lastRow = sheet.getLastRow();
    var lastCol = Math.max(sheet.getLastColumn(), SHEET_HEADERS[name].length);
    if (lastRow === 0) {
      tables[name] = [];
    } else {
      var rawValues = sheet.getRange(1, 1, lastRow, lastCol).getValues();
      var normalized = [];
      for (var r = 0; r < rawValues.length; r++) {
        var rowOut = [];
        for (var c = 0; c < rawValues[r].length; c++) {
          rowOut.push(normalizeCellValue(rawValues[r][c]));
        }
        normalized.push(rowOut);
      }
      tables[name] = normalized;
    }
  }

  var nowIso = new Date().toISOString();
  return {
    spreadsheetId: ss.getId(),
    title: ss.getName(),
    spreadsheetUrl: ss.getUrl(),
    existingSheets: existingSheets,
    missingSheets: missingSheets,
    isSchemaReady: missingSheets.length === 0,
    lastSyncedAt: nowIso,
    serverTimestamp: nowIso,
    apiVersion: API_VERSION,
    tables: tables,
  };
}

function ensureSheetWithHeaders(ss, sheetName) {
  var headers = SHEET_HEADERS[sheetName];
  if (!headers) {
    throw new Error('Unknown worksheet: ' + sheetName);
  }
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getLiveSheetHeaders(sheet, sheetName) {
  var defaultHeaders = SHEET_HEADERS[sheetName] || [];
  if (!sheet || sheet.getLastRow() === 0) {
    return defaultHeaders.slice();
  }
  var colCount = Math.max(sheet.getLastColumn(), 1);
  var raw = sheet.getRange(1, 1, 1, colCount).getValues()[0];
  var cleaned = [];
  for (var i = 0; i < raw.length; i++) {
    cleaned.push(String(raw[i] || '').trim());
  }
  // Trim trailing empty header cells
  while (cleaned.length > 0 && cleaned[cleaned.length - 1] === '') {
    cleaned.pop();
  }
  return cleaned.length > 0 ? cleaned : defaultHeaders.slice();
}

/**
 * Converts either a record object ({ ColumnName: value }) or a positional values array
 * into a column-name map (normalized lowercase key -> value).
 */
function buildIncomingRecordMap(sheetName, recordObj, valuesArr) {
  var map = {};
  var v3Headers = SHEET_HEADERS[sheetName];
  if (!v3Headers) {
    throw new Error('Unknown worksheet: ' + sheetName);
  }

  if (recordObj && typeof recordObj === 'object' && !Array.isArray(recordObj)) {
    var keys = Object.keys(recordObj);
    for (var k = 0; k < keys.length; k++) {
      var key = keys[k];
      var nk = normHeaderKey(key);
      map[nk] = recordObj[key] !== undefined && recordObj[key] !== null ? recordObj[key] : '';
      if (HEADER_ALIASES[nk]) {
        map[normHeaderKey(HEADER_ALIASES[nk])] = map[nk];
      }
    }
    return map;
  }

  if (Array.isArray(valuesArr)) {
    for (var i = 0; i < v3Headers.length; i++) {
      var hKey = normHeaderKey(v3Headers[i]);
      map[hKey] =
        i < valuesArr.length && valuesArr[i] !== undefined && valuesArr[i] !== null
          ? valuesArr[i]
          : '';
    }
    return map;
  }

  throw new Error('Row payload must provide either a record object or a values array.');
}

/**
 * Aligns an incoming record to the ACTUAL live Row 1 headers of the target worksheet.
 * If existingRowValues is supplied (on updateRow), any extra/legacy columns not present
 * in the incoming V3 payload retain their existing cell value rather than being blanked.
 */
function buildAlignedRowForSheet(sheet, sheetName, recordObj, valuesArr, existingRowValues) {
  var liveHeaders = getLiveSheetHeaders(sheet, sheetName);
  var incomingMap = buildIncomingRecordMap(sheetName, recordObj, valuesArr);
  var out = [];

  for (var i = 0; i < liveHeaders.length; i++) {
    var headerName = liveHeaders[i];
    var nk = normHeaderKey(headerName);
    var canonical = HEADER_ALIASES[nk] ? normHeaderKey(HEADER_ALIASES[nk]) : nk;

    if (Object.prototype.hasOwnProperty.call(incomingMap, nk)) {
      out.push(incomingMap[nk]);
    } else if (Object.prototype.hasOwnProperty.call(incomingMap, canonical)) {
      out.push(incomingMap[canonical]);
    } else if (
      existingRowValues &&
      i < existingRowValues.length &&
      existingRowValues[i] !== undefined &&
      existingRowValues[i] !== null
    ) {
      // Preserve untouched custom or legacy columns on update
      out.push(existingRowValues[i]);
    } else if (nk === 'mainprojectcode') {
      // Safe fallback for un-migrated sheets during append
      out.push(incomingMap['projectid'] || '');
    } else if (nk === 'subprojectcode') {
      out.push(incomingMap['subprojectid'] || '');
    } else {
      out.push('');
    }
  }

  return {
    row: out,
    width: liveHeaders.length,
    liveHeaders: liveHeaders,
  };
}

function findPrimaryKeyColumnIndex(sheet, sheetName) {
  var expectedPk = normHeaderKey(SHEET_HEADERS[sheetName][0]);
  var liveHeaders = getLiveSheetHeaders(sheet, sheetName);
  for (var i = 0; i < liveHeaders.length; i++) {
    var nk = normHeaderKey(liveHeaders[i]);
    var canonical = HEADER_ALIASES[nk] ? normHeaderKey(HEADER_ALIASES[nk]) : nk;
    if (nk === expectedPk || canonical === expectedPk) {
      return i + 1; // 1-based column index
    }
  }
  return 1;
}

function findRowByPrimaryKey(sheet, sheetName, recordId, fallbackRowNumber) {
  var targetKey = (recordId || '').toString().trim().toUpperCase();
  var lastRow = sheet.getLastRow();
  var pkCol = findPrimaryKeyColumnIndex(sheet, sheetName);

  if (lastRow >= 2 && targetKey) {
    var keyCol = sheet.getRange(2, pkCol, lastRow - 1, 1).getValues();
    for (var i = 0; i < keyCol.length; i++) {
      var cellKey = (keyCol[i][0] || '').toString().trim().toUpperCase();
      if (cellKey === targetKey) {
        return i + 2;
      }
    }
  }
  if (
    typeof fallbackRowNumber === 'number' &&
    fallbackRowNumber >= 2 &&
    fallbackRowNumber <= lastRow
  ) {
    var existingKey = (sheet.getRange(fallbackRowNumber, pkCol).getValue() || '')
      .toString()
      .trim()
      .toUpperCase();
    if (!targetKey || existingKey === targetKey) {
      return fallbackRowNumber;
    }
  }
  return -1;
}

/**
 * Safely migrates all 8 worksheets to the clean V3 ID-referenced schema while preserving
 * 100% of existing populated row data, resolving ProjectID/SubProjectID lineage where needed,
 * and preserving any custom user-added columns.
 */
function migrateAllSheetsToV3(ss) {
  // Pass 1: Build lookup maps across populated sheets before mutating anything
  // so legacy MainProjectCode/SubProjectCode references can backfill missing IDs cleanly.
  var projectCodeToId = {};
  var subProjectCodeToId = {};
  var subProjectIdToProjectId = {};
  var contractIdToProjectId = {};
  var contractIdToSubProjectId = {};

  function readRawSheet(name) {
    var sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() === 0) return { headers: [], rows: [] };
    var lastRow = sh.getLastRow();
    var lastCol = Math.max(sh.getLastColumn(), 1);
    var values = sh.getRange(1, 1, lastRow, lastCol).getValues();
    var headers = values[0].map(function (h) {
      return String(h || '').trim();
    });
    return {
      headers: headers,
      rows: values.slice(1),
    };
  }

  function findColIdx(headers, candidates) {
    for (var c = 0; c < candidates.length; c++) {
      var want = normHeaderKey(candidates[c]);
      for (var i = 0; i < headers.length; i++) {
        var nk = normHeaderKey(headers[i]);
        var canonical = HEADER_ALIASES[nk] ? normHeaderKey(HEADER_ALIASES[nk]) : nk;
        if (nk === want || canonical === want) return i;
      }
    }
    return -1;
  }

  // Projects lookup
  var rawProjects = readRawSheet('Projects');
  var pIdIdx = findColIdx(rawProjects.headers, ['ProjectID']);
  var pCodeIdx = findColIdx(rawProjects.headers, ['MainProjectCode']);
  for (var pi = 0; pi < rawProjects.rows.length; pi++) {
    var pid = pIdIdx >= 0 ? String(rawProjects.rows[pi][pIdIdx] || '').trim() : '';
    var pcode = pCodeIdx >= 0 ? String(rawProjects.rows[pi][pCodeIdx] || '').trim().toUpperCase() : '';
    if (pid && pcode) {
      projectCodeToId[pcode] = pid;
    }
  }

  // SubProjects lookup
  var rawSub = readRawSheet('SubProjects');
  var spIdIdx = findColIdx(rawSub.headers, ['SubProjectID']);
  var spProjIdIdx = findColIdx(rawSub.headers, ['ProjectID']);
  var spMainCodeIdx = findColIdx(rawSub.headers, ['MainProjectCode']);
  var spCodeIdx = findColIdx(rawSub.headers, ['SubProjectCode']);
  for (var si = 0; si < rawSub.rows.length; si++) {
    var spid = spIdIdx >= 0 ? String(rawSub.rows[si][spIdIdx] || '').trim() : '';
    var spPid = spProjIdIdx >= 0 ? String(rawSub.rows[si][spProjIdIdx] || '').trim() : '';
    var spMCode = spMainCodeIdx >= 0 ? String(rawSub.rows[si][spMainCodeIdx] || '').trim().toUpperCase() : '';
    var spCode = spCodeIdx >= 0 ? String(rawSub.rows[si][spCodeIdx] || '').trim().toUpperCase() : '';
    if (!spPid && spMCode && projectCodeToId[spMCode]) {
      spPid = projectCodeToId[spMCode];
    }
    if (spid && spPid) {
      subProjectIdToProjectId[spid.toUpperCase()] = spPid;
    }
    if (spid && spCode) {
      subProjectCodeToId[spCode] = spid;
    }
  }

  // ContractsTCP lookup
  var rawContracts = readRawSheet('ContractsTCP');
  var cIdIdx = findColIdx(rawContracts.headers, ['ContractID']);
  var cProjIdIdx = findColIdx(rawContracts.headers, ['ProjectID']);
  var cSubIdIdx = findColIdx(rawContracts.headers, ['SubProjectID']);
  var cMainCodeIdx = findColIdx(rawContracts.headers, ['MainProjectCode']);
  var cSubCodeIdx = findColIdx(rawContracts.headers, ['SubProjectCode']);
  for (var ci = 0; ci < rawContracts.rows.length; ci++) {
    var cid = cIdIdx >= 0 ? String(rawContracts.rows[ci][cIdIdx] || '').trim() : '';
    var cSubId = cSubIdIdx >= 0 ? String(rawContracts.rows[ci][cSubIdIdx] || '').trim() : '';
    var cSubCode = cSubCodeIdx >= 0 ? String(rawContracts.rows[ci][cSubCodeIdx] || '').trim().toUpperCase() : '';
    if (!cSubId && cSubCode && subProjectCodeToId[cSubCode]) {
      cSubId = subProjectCodeToId[cSubCode];
    }
    var cPid = cProjIdIdx >= 0 ? String(rawContracts.rows[ci][cProjIdIdx] || '').trim() : '';
    var cMCode = cMainCodeIdx >= 0 ? String(rawContracts.rows[ci][cMainCodeIdx] || '').trim().toUpperCase() : '';
    if (!cPid && cSubId && subProjectIdToProjectId[cSubId.toUpperCase()]) {
      cPid = subProjectIdToProjectId[cSubId.toUpperCase()];
    }
    if (!cPid && cMCode && projectCodeToId[cMCode]) {
      cPid = projectCodeToId[cMCode];
    }
    if (cid) {
      if (cPid) contractIdToProjectId[cid.toUpperCase()] = cPid;
      if (cSubId) contractIdToSubProjectId[cid.toUpperCase()] = cSubId;
    }
  }

  // Pass 2: Migrate each of the 8 worksheets safely
  var summary = [];

  for (var sIdx = 0; sIdx < REQUIRED_SHEETS.length; sIdx++) {
    var sheetName = REQUIRED_SHEETS[sIdx];
    var targetBaseHeaders = SHEET_HEADERS[sheetName];
    var retiredList = RETIRED_COLUMNS_BY_SHEET[sheetName] || [];
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setValues([targetBaseHeaders]);
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
      summary.push({
        sheetName: sheetName,
        rowsPreserved: 0,
        removedColumns: [],
        addedColumns: targetBaseHeaders.slice(),
        preservedCustomColumns: [],
        status: 'CREATED',
      });
      continue;
    }

    var lastRow = sheet.getLastRow();
    var lastCol = Math.max(sheet.getLastColumn(), 1);
    if (lastRow === 0) {
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setValues([targetBaseHeaders]);
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
      summary.push({
        sheetName: sheetName,
        rowsPreserved: 0,
        removedColumns: [],
        addedColumns: targetBaseHeaders.slice(),
        preservedCustomColumns: [],
        status: 'CREATED',
      });
      continue;
    }

    var rawMatrix = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    var rawHeaders = rawMatrix[0].map(function (h) {
      return String(h || '').trim();
    });
    // Trim trailing empty header columns
    var effectiveColCount = rawHeaders.length;
    while (effectiveColCount > 0 && rawHeaders[effectiveColCount - 1] === '') {
      effectiveColCount--;
    }
    rawHeaders = rawHeaders.slice(0, effectiveColCount);

    // Map old headers -> column indices
    var oldHeaderIdx = {};
    var targetNormSet = {};
    for (var th = 0; th < targetBaseHeaders.length; th++) {
      targetNormSet[normHeaderKey(targetBaseHeaders[th])] = true;
    }

    var removedColumns = [];
    var preservedCustomColumns = [];
    var customSourceIndices = [];

    for (var oc = 0; oc < rawHeaders.length; oc++) {
      var origLabel = rawHeaders[oc];
      var nk = normHeaderKey(origLabel);
      if (!nk) continue;
      var canonicalName = HEADER_ALIASES[nk] || origLabel;
      var canonicalNorm = normHeaderKey(canonicalName);

      if (oldHeaderIdx[nk] === undefined) {
        oldHeaderIdx[nk] = oc;
      }
      if (oldHeaderIdx[canonicalNorm] === undefined) {
        oldHeaderIdx[canonicalNorm] = oc;
      }

      if (retiredList.indexOf(nk) !== -1) {
        removedColumns.push(origLabel);
      } else if (!targetNormSet[canonicalNorm]) {
        // Preserve unknown custom columns intact at the right edge
        preservedCustomColumns.push(origLabel);
        customSourceIndices.push(oc);
      }
    }

    var finalHeaders = targetBaseHeaders.concat(preservedCustomColumns);
    var addedColumns = [];
    for (var a = 0; a < targetBaseHeaders.length; a++) {
      var tNorm = normHeaderKey(targetBaseHeaders[a]);
      if (oldHeaderIdx[tNorm] === undefined) {
        addedColumns.push(targetBaseHeaders[a]);
      }
    }

    // Check if sheet is already strictly identical to V3 headers
    var alreadyExact =
      removedColumns.length === 0 &&
      addedColumns.length === 0 &&
      rawHeaders.length === finalHeaders.length;
    if (alreadyExact) {
      for (var eq = 0; eq < finalHeaders.length; eq++) {
        if (normHeaderKey(rawHeaders[eq]) !== normHeaderKey(finalHeaders[eq])) {
          alreadyExact = false;
          break;
        }
      }
    }

    if (alreadyExact) {
      sheet.getRange(1, 1, 1, finalHeaders.length).setValues([finalHeaders]);
      sheet.getRange(1, 1, 1, finalHeaders.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
      summary.push({
        sheetName: sheetName,
        rowsPreserved: Math.max(0, lastRow - 1),
        removedColumns: [],
        addedColumns: [],
        preservedCustomColumns: preservedCustomColumns,
        status: 'ALREADY_CURRENT',
      });
      continue;
    }

    // Remap every populated data row by header name (preserving native cell types)
    var remappedMatrix = [finalHeaders];
    var dataRowsCount = 0;

    for (var r = 1; r < rawMatrix.length; r++) {
      var srcRow = rawMatrix[r];
      // Skip completely blank trailing rows
      var hasAnyValue = false;
      for (var chk = 0; chk < srcRow.length; chk++) {
        if (srcRow[chk] !== '' && srcRow[chk] !== null && srcRow[chk] !== undefined) {
          hasAnyValue = true;
          break;
        }
      }
      if (!hasAnyValue) continue;
      dataRowsCount++;

      var newRow = [];
      for (var col = 0; col < targetBaseHeaders.length; col++) {
        var colName = targetBaseHeaders[col];
        var colNorm = normHeaderKey(colName);
        var srcIdx = oldHeaderIdx[colNorm];
        var val = srcIdx !== undefined ? srcRow[srcIdx] : '';

        // Lineage backfill if an ID was missing on legacy rows
        if ((val === '' || val === null || val === undefined) && colNorm === 'projectid') {
          if (sheetName === 'SubProjects') {
            var oldMCodeIdx = oldHeaderIdx['mainprojectcode'];
            var oldMCode = oldMCodeIdx !== undefined ? String(srcRow[oldMCodeIdx] || '').trim().toUpperCase() : '';
            if (oldMCode && projectCodeToId[oldMCode]) {
              val = projectCodeToId[oldMCode];
            }
          } else if (sheetName === 'ContractsTCP') {
            var cSpIdx = oldHeaderIdx['subprojectid'];
            var cSpId = cSpIdx !== undefined ? String(srcRow[cSpIdx] || '').trim().toUpperCase() : '';
            var cOldMCodeIdx = oldHeaderIdx['mainprojectcode'];
            var cOldMCode = cOldMCodeIdx !== undefined ? String(srcRow[cOldMCodeIdx] || '').trim().toUpperCase() : '';
            if (cSpId && subProjectIdToProjectId[cSpId]) {
              val = subProjectIdToProjectId[cSpId];
            } else if (cOldMCode && projectCodeToId[cOldMCode]) {
              val = projectCodeToId[cOldMCode];
            }
          } else if (sheetName === 'ContractPayments') {
            var pConIdx = oldHeaderIdx['contractid'];
            var pConId = pConIdx !== undefined ? String(srcRow[pConIdx] || '').trim().toUpperCase() : '';
            var pSpIdx = oldHeaderIdx['subprojectid'];
            var pSpId = pSpIdx !== undefined ? String(srcRow[pSpIdx] || '').trim().toUpperCase() : '';
            var pOldMCodeIdx = oldHeaderIdx['mainprojectcode'];
            var pOldMCode = pOldMCodeIdx !== undefined ? String(srcRow[pOldMCodeIdx] || '').trim().toUpperCase() : '';
            if (pConId && contractIdToProjectId[pConId]) {
              val = contractIdToProjectId[pConId];
            } else if (pSpId && subProjectIdToProjectId[pSpId]) {
              val = subProjectIdToProjectId[pSpId];
            } else if (pOldMCode && projectCodeToId[pOldMCode]) {
              val = projectCodeToId[pOldMCode];
            }
          }
        }

        if ((val === '' || val === null || val === undefined) && colNorm === 'subprojectid') {
          var oldSpCodeIdx = oldHeaderIdx['subprojectcode'];
          var oldSpCode = oldSpCodeIdx !== undefined ? String(srcRow[oldSpCodeIdx] || '').trim().toUpperCase() : '';
          if (oldSpCode && subProjectCodeToId[oldSpCode]) {
            val = subProjectCodeToId[oldSpCode];
          } else if (sheetName === 'ContractPayments') {
            var payConIdx = oldHeaderIdx['contractid'];
            var payConId = payConIdx !== undefined ? String(srcRow[payConIdx] || '').trim().toUpperCase() : '';
            if (payConId && contractIdToSubProjectId[payConId]) {
              val = contractIdToSubProjectId[payConId];
            }
          }
        }

        // Projects fallback: if ProjectName was empty, preserve UnitIdentifier/SiteName gracefully
        if (sheetName === 'Projects' && colNorm === 'projectname' && (val === '' || val === null || val === undefined)) {
          var uIdx = oldHeaderIdx['unitidentifier'];
          var sIdxCol = oldHeaderIdx['sitename'];
          var fallbackName =
            (sIdxCol !== undefined ? String(srcRow[sIdxCol] || '').trim() : '') +
            (uIdx !== undefined && String(srcRow[uIdx] || '').trim()
              ? ' — ' + String(srcRow[uIdx] || '').trim()
              : '');
          val = fallbackName || '';
        }

        newRow.push(val !== undefined && val !== null ? val : '');
      }

      // Append any preserved custom columns verbatim
      for (var cust = 0; cust < customSourceIndices.length; cust++) {
        var cVal = srcRow[customSourceIndices[cust]];
        newRow.push(cVal !== undefined && cVal !== null ? cVal : '');
      }

      remappedMatrix.push(newRow);
    }

    // Rewrite sheet cleanly in one batch
    sheet.clearContents();
    sheet
      .getRange(1, 1, remappedMatrix.length, finalHeaders.length)
      .setValues(remappedMatrix);
    sheet.getRange(1, 1, 1, finalHeaders.length).setFontWeight('bold');
    sheet.setFrozenRows(1);

    // Trim unused trailing columns if the table became narrower
    var maxCols = sheet.getMaxColumns();
    if (maxCols > finalHeaders.length) {
      sheet.deleteColumns(finalHeaders.length + 1, maxCols - finalHeaders.length);
    }

    summary.push({
      sheetName: sheetName,
      rowsPreserved: dataRowsCount,
      removedColumns: removedColumns,
      addedColumns: addedColumns,
      preservedCustomColumns: preservedCustomColumns,
      status: 'MIGRATED',
    });
  }

  SpreadsheetApp.flush();
  return summary;
}

function doGet(e) {
  try {
    var params = (e && e.parameter) || {};
    var action = (params.action || 'inspectAndLoad').toString().trim();
    var spreadsheetId = (params.spreadsheetId || '').toString().trim();
    var ss = getSpreadsheet(spreadsheetId);

    if (action === 'healthCheck' || action === 'ping') {
      return jsonResponse({
        ok: true,
        action: action,
        data: buildHealthPayload(ss),
      });
    }

    if (action === 'verifyRecord') {
      var vSheetName = (params.sheetName || '').toString().trim();
      var vRecordId = (params.recordId || '').toString().trim();
      if (!SHEET_HEADERS[vSheetName]) {
        throw new Error('Unknown worksheet: ' + vSheetName);
      }
      if (!vRecordId) {
        throw new Error('recordId is required for verifyRecord.');
      }
      var vSheet = ss.getSheetByName(vSheetName);
      var foundRow = vSheet
        ? findRowByPrimaryKey(vSheet, vSheetName, vRecordId, -1)
        : -1;
      return jsonResponse({
        ok: true,
        action: 'verifyRecord',
        data: {
          spreadsheetId: ss.getId(),
          sheetName: vSheetName,
          recordId: vRecordId,
          exists: foundRow !== -1,
          rowNumber: foundRow,
          serverTimestamp: new Date().toISOString(),
          apiVersion: API_VERSION,
        },
      });
    }

    if (action === 'inspectAndLoad') {
      return jsonResponse({
        ok: true,
        action: 'inspectAndLoad',
        data: inspectSpreadsheetData(ss),
      });
    }

    return jsonResponse({
      ok: false,
      error: 'Unsupported GET action: ' + action,
      apiVersion: API_VERSION,
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
      apiVersion: API_VERSION,
    });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var lockAcquired = false;

  try {
    lock.waitLock(25000);
    lockAcquired = true;

    var rawBody =
      e && e.postData && e.postData.contents ? e.postData.contents : '{}';
    var payload;
    try {
      payload = JSON.parse(rawBody);
    } catch (parseErr) {
      throw new Error('Invalid JSON request payload.');
    }

    var action = (payload.action || '').toString().trim();
    var ss = getSpreadsheet(payload.spreadsheetId);

    if (action === 'initializeSchema') {
      var seedData = payload.seedData || null;
      for (var i = 0; i < REQUIRED_SHEETS.length; i++) {
        var tabName = REQUIRED_SHEETS[i];
        var sheet = ensureSheetWithHeaders(ss, tabName);
        if (
          seedData &&
          Array.isArray(seedData[tabName]) &&
          seedData[tabName].length > 0 &&
          sheet.getLastRow() <= 1
        ) {
          var liveWidth = getLiveSheetHeaders(sheet, tabName).length;
          var normalizedSeed = seedData[tabName].map(function (row) {
            return buildAlignedRowForSheet(sheet, tabName, null, row, null).row;
          });
          sheet
            .getRange(2, 1, normalizedSeed.length, liveWidth)
            .setValues(normalizedSeed);
        }
      }
      SpreadsheetApp.flush();
      return jsonResponse({
        ok: true,
        action: 'initializeSchema',
        data: inspectSpreadsheetData(ss),
      });
    }

    if (action === 'migrateSchema') {
      var migrationSummary = migrateAllSheetsToV3(ss);
      var refreshed = inspectSpreadsheetData(ss);
      refreshed.migrationSummary = migrationSummary;
      return jsonResponse({
        ok: true,
        action: 'migrateSchema',
        data: refreshed,
      });
    }

    if (action === 'appendRow') {
      var sheetName = (payload.sheetName || '').toString().trim();
      var sheetToAppend = ensureSheetWithHeaders(ss, sheetName);
      var alignedAppend = buildAlignedRowForSheet(
        sheetToAppend,
        sheetName,
        payload.record || null,
        payload.values || null,
        null
      );
      var pkColIdx = findPrimaryKeyColumnIndex(sheetToAppend, sheetName) - 1;
      var primaryKey = String(
        alignedAppend.row[pkColIdx] || payload.recordId || ''
      ).trim();
      if (!primaryKey) {
        throw new Error(
          'Primary key is required to append a row to ' + sheetName
        );
      }
      var dupRow = findRowByPrimaryKey(sheetToAppend, sheetName, primaryKey, -1);
      if (dupRow !== -1) {
        throw new Error(
          'Duplicate record blocked: "' +
            primaryKey +
            '" already exists in ' +
            sheetName +
            ' (Row ' +
            dupRow +
            ').'
        );
      }
      var nextRow = sheetToAppend.getLastRow() + 1;
      sheetToAppend
        .getRange(nextRow, 1, 1, alignedAppend.width)
        .setValues([alignedAppend.row]);
      SpreadsheetApp.flush();
      return jsonResponse({
        ok: true,
        action: 'appendRow',
        data: {
          spreadsheetId: ss.getId(),
          sheetName: sheetName,
          recordId: primaryKey,
          rowNumber: nextRow,
          serverTimestamp: new Date().toISOString(),
          apiVersion: API_VERSION,
        },
      });
    }

    if (action === 'appendRows') {
      var operations = Array.isArray(payload.operations)
        ? payload.operations
        : [];
      if (operations.length === 0) {
        throw new Error('appendRows requires at least one operation.');
      }
      // Pre-validate all operations for duplicates before mutating any sheet
      var preparedOps = [];
      for (var opIdx = 0; opIdx < operations.length; opIdx++) {
        var op = operations[opIdx];
        var opSheetName = (op.sheetName || '').toString().trim();
        var opSheet = ensureSheetWithHeaders(ss, opSheetName);
        var opRecords = Array.isArray(op.records) ? op.records : null;
        var opRows = Array.isArray(op.rows) ? op.rows : [];
        var itemCount = opRecords ? opRecords.length : opRows.length;
        var opPkColIdx = findPrimaryKeyColumnIndex(opSheet, opSheetName) - 1;
        var opWidth = getLiveSheetHeaders(opSheet, opSheetName).length;
        var normalizedRows = [];
        var seenKeys = {};

        for (var rIdx = 0; rIdx < itemCount; rIdx++) {
          var aligned = buildAlignedRowForSheet(
            opSheet,
            opSheetName,
            opRecords ? opRecords[rIdx] : null,
            opRows[rIdx] || null,
            null
          );
          var pk = String(aligned.row[opPkColIdx] || '').trim();
          var pkUpper = pk.toUpperCase();
          if (!pk) {
            throw new Error(
              'Primary key is required in batch append for ' + opSheetName
            );
          }
          if (seenKeys[pkUpper]) {
            throw new Error(
              'Duplicate primary key "' + pk + '" in batch for ' + opSheetName
            );
          }
          seenKeys[pkUpper] = true;
          if (findRowByPrimaryKey(opSheet, opSheetName, pk, -1) !== -1) {
            throw new Error(
              'Duplicate record blocked: "' +
                pk +
                '" already exists in ' +
                opSheetName +
                '.'
            );
          }
          normalizedRows.push(aligned.row);
        }

        preparedOps.push({
          sheet: opSheet,
          sheetName: opSheetName,
          width: opWidth,
          rows: normalizedRows,
        });
      }

      for (var wIdx = 0; wIdx < preparedOps.length; wIdx++) {
        var item = preparedOps[wIdx];
        if (item.rows.length > 0) {
          var startRow = item.sheet.getLastRow() + 1;
          item.sheet
            .getRange(startRow, 1, item.rows.length, item.width)
            .setValues(item.rows);
        }
      }

      SpreadsheetApp.flush();
      return jsonResponse({
        ok: true,
        action: 'appendRows',
        data: {
          spreadsheetId: ss.getId(),
          committedOperations: preparedOps.length,
          serverTimestamp: new Date().toISOString(),
          apiVersion: API_VERSION,
        },
      });
    }

    if (action === 'updateRow') {
      var updSheetName = (payload.sheetName || '').toString().trim();
      var updSheet = ss.getSheetByName(updSheetName);
      if (!updSheet) {
        throw new Error('Worksheet "' + updSheetName + '" does not exist.');
      }
      var updRecordId = String(
        payload.recordId ||
          (payload.record && payload.record[SHEET_HEADERS[updSheetName][0]]) ||
          (Array.isArray(payload.values) ? payload.values[0] : '') ||
          ''
      ).trim();
      if (!updRecordId) {
        throw new Error('recordId is required to update a row.');
      }
      var targetRow = findRowByPrimaryKey(
        updSheet,
        updSheetName,
        updRecordId,
        payload.rowNumber
      );
      if (targetRow === -1) {
        throw new Error(
          'Record "' +
            updRecordId +
            '" was not found in ' +
            updSheetName +
            '. Please click Sync Now to refresh latest rows.'
        );
      }
      var liveWidth = getLiveSheetHeaders(updSheet, updSheetName).length;
      var existingRowValues = updSheet
        .getRange(targetRow, 1, 1, liveWidth)
        .getValues()[0];
      var alignedUpdate = buildAlignedRowForSheet(
        updSheet,
        updSheetName,
        payload.record || null,
        payload.values || null,
        existingRowValues
      );
      updSheet
        .getRange(targetRow, 1, 1, alignedUpdate.width)
        .setValues([alignedUpdate.row]);
      SpreadsheetApp.flush();
      return jsonResponse({
        ok: true,
        action: 'updateRow',
        data: {
          spreadsheetId: ss.getId(),
          sheetName: updSheetName,
          recordId: updRecordId,
          rowNumber: targetRow,
          serverTimestamp: new Date().toISOString(),
          apiVersion: API_VERSION,
        },
      });
    }

    if (action === 'deleteRow') {
      var delSheetName = (payload.sheetName || '').toString().trim();
      var delSheet = ss.getSheetByName(delSheetName);
      if (!delSheet) {
        throw new Error('Worksheet "' + delSheetName + '" does not exist.');
      }
      var delRecordId = (payload.recordId || '').toString().trim();
      if (!delRecordId) {
        throw new Error('recordId is required to delete a row.');
      }
      var delRow = findRowByPrimaryKey(
        delSheet,
        delSheetName,
        delRecordId,
        payload.rowNumber
      );
      if (delRow === -1) {
        throw new Error(
          'Record "' +
            delRecordId +
            '" was not found in ' +
            delSheetName +
            '. It may have already been deleted.'
        );
      }
      delSheet.deleteRow(delRow);
      SpreadsheetApp.flush();
      return jsonResponse({
        ok: true,
        action: 'deleteRow',
        data: {
          spreadsheetId: ss.getId(),
          sheetName: delSheetName,
          recordId: delRecordId,
          deletedRowNumber: delRow,
          serverTimestamp: new Date().toISOString(),
          apiVersion: API_VERSION,
        },
      });
    }

    return jsonResponse({
      ok: false,
      error: 'Unsupported POST action: ' + action,
      apiVersion: API_VERSION,
    });
  } catch (err) {
    return jsonResponse({
      ok: false,
      error: err && err.message ? err.message : String(err),
      apiVersion: API_VERSION,
    });
  } finally {
    if (lockAcquired) {
      lock.releaseLock();
    }
  }
}
