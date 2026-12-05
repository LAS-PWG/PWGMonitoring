/**
 * SiteTrack Pro — Google Apps Script Web App Database Bridge (Code.gs)
 * API Version: 3.2.0 (Clean ID-Referenced Schema + Check No + Safe Data-Preserving Migration & Blank Column Cleanup)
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
 *   7. ContractPayments  (A:W — 23 cols) PK: PaymentID (Col A) -> ContractID, ProjectID, SubProjectID
 *   8. UserAccounts      (A:K — 11 cols) PK: UserID (Col A)
 *
 * Zero-Data-Loss Guarantees:
 *   - All reads return actual Row 1 headers (bounded strictly by getLastColumn()) so the frontend parses by column name.
 *   - All writes (appendRow, appendRows, updateRow) align incoming records to the
 *     actual live Row 1 headers of each worksheet, preventing column shifts even on
 *     un-migrated populated sheets.
 *   - migrateSchema safely remaps every populated row by header name (ignoring spaces/hyphens),
 *     backfills any missing ProjectID/SubProjectID/ContractID/PaymentID values so zero rows are ever orphaned,
 *     drops retired legacy code columns (MainProjectCode, SubProjectCode), removes empty interior and trailing
 *     blank columns across all 8 sheets, and preserves all kept/renamed and custom data columns intact.
 *
 * Supported GET actions:
 *   - healthCheck     : Verifies spreadsheet ID, worksheets, server timestamp & API version
 *   - ping            : Backward-compatible alias of healthCheck
 *   - inspectAndLoad  : Returns verified metadata + all 8 worksheet tables (no auto-seeding)
 *   - verifyRecord    : Checks if a primary key exists in a worksheet (used for timeout commit checks)
 *
 * Supported POST actions (serialized via LockService + SpreadsheetApp.flush()):
 *   - initializeSchema: Creates missing tabs/headers (optional starter seed for empty lookup tabs)
 *   - migrateSchema   : Safely migrates populated tabs to V3 ID schema, backfills missing IDs, and deletes blank columns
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

var API_VERSION = '3.2.0';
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
    'CheckNumber',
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

// Header aliases (normalized alphanumeric lowercase -> canonical V3 header name) so renamed columns keep data
var HEADER_ALIASES = {
  projectid: 'ProjectID',
  projectname: 'ProjectName',
  subprojectid: 'SubProjectID',
  subprojectname: 'SubProjectName',
  contractid: 'ContractID',
  tcpid: 'TCPID',
  parentcontractid: 'ParentContractID',
  paymentid: 'PaymentID',
  birtaxbreakdownjson: 'BIRTaxBreakdownJSON',
  userid: 'UserID',
  sitecode: 'SiteCode',
  sitename: 'SiteName',
  typecode: 'TypeCode',
  typename: 'TypeName',
  contractorcode: 'ContractorCode',
  contractorname: 'ContractorName',
  checknumber: 'CheckNumber',
  checkno: 'CheckNumber',
  chequeno: 'CheckNumber',
  chequenumber: 'CheckNumber',
};

function normHeaderKey(raw) {
  return String(raw || '')
    .replace(/^\uFEFF/, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');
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
    var lastCol = sheet.getLastColumn();
    if (lastRow === 0 || lastCol === 0) {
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

  // Safely auto-append newly introduced canonical columns (e.g. CheckNumber)
  // when a non-empty value is being written to an existing sheet that hasn't run migrateSchema yet.
  var canonicalHeaders = SHEET_HEADERS[sheetName] || [];
  var liveCanonicalSet = {};
  for (var li = 0; li < liveHeaders.length; li++) {
    var lnk = normHeaderKey(liveHeaders[li]);
    var lCanon = HEADER_ALIASES[lnk] ? normHeaderKey(HEADER_ALIASES[lnk]) : lnk;
    liveCanonicalSet[lnk] = true;
    liveCanonicalSet[lCanon] = true;
  }
  for (var ci = 0; ci < canonicalHeaders.length; ci++) {
    var canonCol = canonicalHeaders[ci];
    var cnk = normHeaderKey(canonCol);
    if (
      !liveCanonicalSet[cnk] &&
      Object.prototype.hasOwnProperty.call(incomingMap, cnk) &&
      String(incomingMap[cnk] !== undefined && incomingMap[cnk] !== null ? incomingMap[cnk] : '').trim() !== ''
    ) {
      var newColIdx = liveHeaders.length + 1;
      ensureSheetColumnCapacity(sheet, newColIdx);
      sheet.getRange(1, newColIdx).setValue(canonCol).setFontWeight('bold');
      liveHeaders.push(canonCol);
      liveCanonicalSet[cnk] = true;
    }
  }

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

function ensureSheetColumnCapacity(sheet, requiredCols) {
  var maxCols = sheet.getMaxColumns();
  if (maxCols < requiredCols) {
    sheet.insertColumnsAfter(maxCols, requiredCols - maxCols);
  }
}

function trimTrailingBlankColumns(sheet, keepCols) {
  var safeKeep = Math.max(1, keepCols);
  var maxCols = sheet.getMaxColumns();
  if (maxCols <= safeKeep) return 0;
  try {
    if (sheet.getFrozenColumns && sheet.getFrozenColumns() > safeKeep) {
      sheet.setFrozenColumns(0);
    }
    sheet.deleteColumns(safeKeep + 1, maxCols - safeKeep);
    return maxCols - safeKeep;
  } catch (err) {
    return 0;
  }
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
  // Safe fallback for legacy un-migrated tabs where MainProjectCode / SubProjectCode was Col A
  if (sheetName === 'Projects') {
    for (var j = 0; j < liveHeaders.length; j++) {
      if (normHeaderKey(liveHeaders[j]) === 'mainprojectcode') return j + 1;
    }
  }
  if (sheetName === 'SubProjects') {
    for (var k = 0; k < liveHeaders.length; k++) {
      if (normHeaderKey(liveHeaders[k]) === 'subprojectcode') return k + 1;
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
 * 100% of existing populated row data, backfilling any missing primary/foreign IDs,
 * preserving custom data columns, and deleting all empty interior & trailing blank columns.
 */
function migrateAllSheetsToV3(ss) {
  var projectCodeToId = {};
  var projectNameToId = {};
  var projectRowIndexToId = {};
  var subProjectCodeToId = {};
  var subProjectNameToId = {};
  var subProjectIdToProjectId = {};
  var subProjectRowIndexToId = {};
  var contractIdToProjectId = {};
  var contractIdToSubProjectId = {};
  var contractRowIndexToId = {};

  function readRawSheet(name) {
    var sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() === 0 || sh.getLastColumn() === 0) {
      return { headers: [], rows: [] };
    }
    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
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

  function rowHasAnyValue(row) {
    for (var i = 0; i < row.length; i++) {
      if (row[i] !== '' && row[i] !== null && row[i] !== undefined) {
        if (typeof row[i] === 'string' && row[i].trim() === '') continue;
        return true;
      }
    }
    return false;
  }

  function extractMaxPrefixNumber(rows, colIdx, prefix) {
    var maxNum = 0;
    if (colIdx < 0) return 0;
    var re = new RegExp('^' + prefix + '-(\\d+)$', 'i');
    for (var i = 0; i < rows.length; i++) {
      var m = String(rows[i][colIdx] || '').trim().match(re);
      if (m) {
        var n = parseInt(m[1], 10);
        if (!isNaN(n) && n > maxNum) maxNum = n;
      }
    }
    return maxNum;
  }

  function formatSeqId(prefix, num) {
    var s = String(num);
    while (s.length < 4) s = '0' + s;
    return prefix + '-' + s;
  }

  // Pass 1: Build lookup maps across populated sheets & pre-assign IDs for any populated rows missing a PK
  var rawProjects = readRawSheet('Projects');
  var pIdIdx = findColIdx(rawProjects.headers, ['ProjectID']);
  var pCodeIdx = findColIdx(rawProjects.headers, ['MainProjectCode', 'ProjectCode']);
  var pNameIdx = findColIdx(rawProjects.headers, ['ProjectName']);
  var nextPrjNum = extractMaxPrefixNumber(rawProjects.rows, pIdIdx, 'PRJ') + 1;

  for (var pi = 0; pi < rawProjects.rows.length; pi++) {
    if (!rowHasAnyValue(rawProjects.rows[pi])) continue;
    var pid = pIdIdx >= 0 ? String(rawProjects.rows[pi][pIdIdx] || '').trim() : '';
    var pcode = pCodeIdx >= 0 ? String(rawProjects.rows[pi][pCodeIdx] || '').trim().toUpperCase() : '';
    var pname = pNameIdx >= 0 ? String(rawProjects.rows[pi][pNameIdx] || '').trim().toLowerCase() : '';
    if (!pid) {
      pid = formatSeqId('PRJ', nextPrjNum++);
    }
    projectRowIndexToId[pi] = pid;
    if (pcode) projectCodeToId[pcode] = pid;
    if (pname && !projectNameToId[pname]) projectNameToId[pname] = pid;
  }

  var rawSub = readRawSheet('SubProjects');
  var spIdIdx = findColIdx(rawSub.headers, ['SubProjectID']);
  var spProjIdIdx = findColIdx(rawSub.headers, ['ProjectID']);
  var spMainCodeIdx = findColIdx(rawSub.headers, ['MainProjectCode', 'ProjectCode']);
  var spCodeIdx = findColIdx(rawSub.headers, ['SubProjectCode']);
  var spNameIdx = findColIdx(rawSub.headers, ['SubProjectName']);
  var nextSubNum = extractMaxPrefixNumber(rawSub.rows, spIdIdx, 'SUB') + 1;

  for (var si = 0; si < rawSub.rows.length; si++) {
    if (!rowHasAnyValue(rawSub.rows[si])) continue;
    var spid = spIdIdx >= 0 ? String(rawSub.rows[si][spIdIdx] || '').trim() : '';
    var spPid = spProjIdIdx >= 0 ? String(rawSub.rows[si][spProjIdIdx] || '').trim() : '';
    var spMCode = spMainCodeIdx >= 0 ? String(rawSub.rows[si][spMainCodeIdx] || '').trim().toUpperCase() : '';
    var spCode = spCodeIdx >= 0 ? String(rawSub.rows[si][spCodeIdx] || '').trim().toUpperCase() : '';
    var spName = spNameIdx >= 0 ? String(rawSub.rows[si][spNameIdx] || '').trim().toLowerCase() : '';
    if (!spid) {
      spid = formatSeqId('SUB', nextSubNum++);
    }
    subProjectRowIndexToId[si] = spid;
    if (!spPid && spMCode && projectCodeToId[spMCode]) {
      spPid = projectCodeToId[spMCode];
    }
    if (spid && spPid) {
      subProjectIdToProjectId[spid.toUpperCase()] = spPid;
    }
    if (spid && spCode) {
      subProjectCodeToId[spCode] = spid;
    }
    if (spid && spName && !subProjectNameToId[spName]) {
      subProjectNameToId[spName] = spid;
    }
  }

  var rawContracts = readRawSheet('ContractsTCP');
  var cIdIdx = findColIdx(rawContracts.headers, ['ContractID']);
  var cProjIdIdx = findColIdx(rawContracts.headers, ['ProjectID']);
  var cSubIdIdx = findColIdx(rawContracts.headers, ['SubProjectID']);
  var cMainCodeIdx = findColIdx(rawContracts.headers, ['MainProjectCode', 'ProjectCode']);
  var cSubCodeIdx = findColIdx(rawContracts.headers, ['SubProjectCode']);
  var cSubNameIdx = findColIdx(rawContracts.headers, ['SubProjectName']);
  var nextConNum = extractMaxPrefixNumber(rawContracts.rows, cIdIdx, 'CON') + 1;

  for (var ci = 0; ci < rawContracts.rows.length; ci++) {
    if (!rowHasAnyValue(rawContracts.rows[ci])) continue;
    var cid = cIdIdx >= 0 ? String(rawContracts.rows[ci][cIdIdx] || '').trim() : '';
    if (!cid) {
      cid = formatSeqId('CON', nextConNum++);
    }
    contractRowIndexToId[ci] = cid;

    var cSubId = cSubIdIdx >= 0 ? String(rawContracts.rows[ci][cSubIdIdx] || '').trim() : '';
    var cSubCode = cSubCodeIdx >= 0 ? String(rawContracts.rows[ci][cSubCodeIdx] || '').trim().toUpperCase() : '';
    var cSubName = cSubNameIdx >= 0 ? String(rawContracts.rows[ci][cSubNameIdx] || '').trim().toLowerCase() : '';
    if (!cSubId && cSubCode && subProjectCodeToId[cSubCode]) {
      cSubId = subProjectCodeToId[cSubCode];
    }
    if (!cSubId && cSubName && subProjectNameToId[cSubName]) {
      cSubId = subProjectNameToId[cSubName];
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

  var rawPayments = readRawSheet('ContractPayments');
  var payIdIdx = findColIdx(rawPayments.headers, ['PaymentID']);
  var nextPayNum = extractMaxPrefixNumber(rawPayments.rows, payIdIdx, 'PAY') + 1;

  // Pass 2: Migrate each of the 8 worksheets safely & delete all empty blank columns
  var summary = [];

  for (var sIdx = 0; sIdx < REQUIRED_SHEETS.length; sIdx++) {
    var sheetName = REQUIRED_SHEETS[sIdx];
    var targetBaseHeaders = SHEET_HEADERS[sheetName];
    var retiredList = RETIRED_COLUMNS_BY_SHEET[sheetName] || [];
    var sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      ensureSheetColumnCapacity(sheet, targetBaseHeaders.length);
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setValues([targetBaseHeaders]);
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
      var createdTrimmed = trimTrailingBlankColumns(sheet, targetBaseHeaders.length);
      summary.push({
        sheetName: sheetName,
        rowsPreserved: 0,
        removedColumns: [],
        addedColumns: targetBaseHeaders.slice(),
        preservedCustomColumns: [],
        deletedBlankColumns: createdTrimmed,
        backfilledIdsCount: 0,
        status: 'CREATED',
      });
      continue;
    }

    var lastRow = sheet.getLastRow();
    var lastCol = sheet.getLastColumn();
    if (lastRow === 0 || lastCol === 0) {
      ensureSheetColumnCapacity(sheet, targetBaseHeaders.length);
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setValues([targetBaseHeaders]);
      sheet.getRange(1, 1, 1, targetBaseHeaders.length).setFontWeight('bold');
      sheet.setFrozenRows(1);
      var emptyTrimmed = trimTrailingBlankColumns(sheet, targetBaseHeaders.length);
      summary.push({
        sheetName: sheetName,
        rowsPreserved: 0,
        removedColumns: [],
        addedColumns: targetBaseHeaders.slice(),
        preservedCustomColumns: [],
        deletedBlankColumns: emptyTrimmed,
        backfilledIdsCount: 0,
        status: 'CREATED',
      });
      continue;
    }

    var rawMatrix = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    var rawHeaders = rawMatrix[0].map(function (h) {
      return String(h || '').trim();
    });

    var oldHeaderIdx = {};
    var targetNormSet = {};
    for (var th = 0; th < targetBaseHeaders.length; th++) {
      targetNormSet[normHeaderKey(targetBaseHeaders[th])] = true;
    }

    var removedColumns = [];
    var preservedCustomColumns = [];
    var customSourceIndices = [];
    var interiorBlankColsDropped = 0;
    var recoveredUnnamedCount = 0;

    for (var oc = 0; oc < rawHeaders.length; oc++) {
      var origLabel = rawHeaders[oc];
      var nk = normHeaderKey(origLabel);
      if (!nk) {
        // Check if this blank-header column actually holds any data in rows 2+
        var colHasData = false;
        for (var dr = 1; dr < rawMatrix.length; dr++) {
          var cellV = rawMatrix[dr][oc];
          if (
            cellV !== '' &&
            cellV !== null &&
            cellV !== undefined &&
            !(typeof cellV === 'string' && cellV.trim() === '')
          ) {
            colHasData = true;
            break;
          }
        }
        if (colHasData) {
          recoveredUnnamedCount++;
          preservedCustomColumns.push('RecoveredCol_' + recoveredUnnamedCount);
          customSourceIndices.push(oc);
        } else {
          interiorBlankColsDropped++;
        }
        continue;
      }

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

    // Check if any populated row needs ID backfill even if headers look current
    var needsRowBackfill = false;
    var pkNorm = normHeaderKey(targetBaseHeaders[0]);
    var livePkIdx = oldHeaderIdx[pkNorm];
    if (
      sheetName === 'Projects' ||
      sheetName === 'SubProjects' ||
      sheetName === 'ContractsTCP' ||
      sheetName === 'ContractPayments'
    ) {
      var liveProjIdIdx = oldHeaderIdx['projectid'];
      for (var br = 1; br < rawMatrix.length; br++) {
        if (!rowHasAnyValue(rawMatrix[br])) continue;
        if (livePkIdx === undefined || String(rawMatrix[br][livePkIdx] || '').trim() === '') {
          needsRowBackfill = true;
          break;
        }
        if (
          liveProjIdIdx !== undefined &&
          String(rawMatrix[br][liveProjIdIdx] || '').trim() === ''
        ) {
          needsRowBackfill = true;
          break;
        }
      }
    }

    var alreadyExact =
      removedColumns.length === 0 &&
      addedColumns.length === 0 &&
      interiorBlankColsDropped === 0 &&
      !needsRowBackfill &&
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
      // ALWAYS trim unused trailing blank columns even on ALREADY_CURRENT sheets
      var trimmedCurrent = trimTrailingBlankColumns(sheet, finalHeaders.length);
      summary.push({
        sheetName: sheetName,
        rowsPreserved: Math.max(0, lastRow - 1),
        removedColumns: [],
        addedColumns: [],
        preservedCustomColumns: preservedCustomColumns,
        deletedBlankColumns: trimmedCurrent,
        backfilledIdsCount: 0,
        status: trimmedCurrent > 0 ? 'MIGRATED' : 'ALREADY_CURRENT',
      });
      continue;
    }

    // Remap every populated data row by header name (preserving native cell types)
    var remappedMatrix = [finalHeaders];
    var dataRowsCount = 0;
    var backfilledIdsCount = 0;

    for (var r = 1; r < rawMatrix.length; r++) {
      var srcRow = rawMatrix[r];
      if (!rowHasAnyValue(srcRow)) continue;
      dataRowsCount++;
      var dataIdx = r - 1;

      var newRow = [];
      for (var col = 0; col < targetBaseHeaders.length; col++) {
        var colName = targetBaseHeaders[col];
        var colNorm = normHeaderKey(colName);
        var srcIdx = oldHeaderIdx[colNorm];
        var val = srcIdx !== undefined ? srcRow[srcIdx] : '';

        var isEmptyVal =
          val === '' ||
          val === null ||
          val === undefined ||
          (typeof val === 'string' && val.trim() === '');

        // Backfill missing primary keys & foreign IDs so zero populated rows are ever orphaned
        if (isEmptyVal && colNorm === 'projectid') {
          if (sheetName === 'Projects' && projectRowIndexToId[dataIdx]) {
            val = projectRowIndexToId[dataIdx];
            backfilledIdsCount++;
          } else if (sheetName === 'SubProjects') {
            var oldMCodeIdx = oldHeaderIdx['mainprojectcode'];
            var oldMCode =
              oldMCodeIdx !== undefined
                ? String(srcRow[oldMCodeIdx] || '').trim().toUpperCase()
                : '';
            if (oldMCode && projectCodeToId[oldMCode]) {
              val = projectCodeToId[oldMCode];
              backfilledIdsCount++;
            }
          } else if (sheetName === 'ContractsTCP') {
            var cSpIdx = oldHeaderIdx['subprojectid'];
            var cSpId =
              cSpIdx !== undefined
                ? String(srcRow[cSpIdx] || '').trim().toUpperCase()
                : '';
            var cOldMCodeIdx = oldHeaderIdx['mainprojectcode'];
            var cOldMCode =
              cOldMCodeIdx !== undefined
                ? String(srcRow[cOldMCodeIdx] || '').trim().toUpperCase()
                : '';
            if (cSpId && subProjectIdToProjectId[cSpId]) {
              val = subProjectIdToProjectId[cSpId];
              backfilledIdsCount++;
            } else if (cOldMCode && projectCodeToId[cOldMCode]) {
              val = projectCodeToId[cOldMCode];
              backfilledIdsCount++;
            }
          } else if (sheetName === 'ContractPayments') {
            var pConIdx = oldHeaderIdx['contractid'];
            var pConId =
              pConIdx !== undefined
                ? String(srcRow[pConIdx] || '').trim().toUpperCase()
                : '';
            var pSpIdx = oldHeaderIdx['subprojectid'];
            var pSpId =
              pSpIdx !== undefined
                ? String(srcRow[pSpIdx] || '').trim().toUpperCase()
                : '';
            var pOldMCodeIdx = oldHeaderIdx['mainprojectcode'];
            var pOldMCode =
              pOldMCodeIdx !== undefined
                ? String(srcRow[pOldMCodeIdx] || '').trim().toUpperCase()
                : '';
            if (pConId && contractIdToProjectId[pConId]) {
              val = contractIdToProjectId[pConId];
              backfilledIdsCount++;
            } else if (pSpId && subProjectIdToProjectId[pSpId]) {
              val = subProjectIdToProjectId[pSpId];
              backfilledIdsCount++;
            } else if (pOldMCode && projectCodeToId[pOldMCode]) {
              val = projectCodeToId[pOldMCode];
              backfilledIdsCount++;
            }
          }
        }

        if (isEmptyVal && colNorm === 'subprojectid') {
          if (sheetName === 'SubProjects' && subProjectRowIndexToId[dataIdx]) {
            val = subProjectRowIndexToId[dataIdx];
            backfilledIdsCount++;
          } else {
            var oldSpCodeIdx = oldHeaderIdx['subprojectcode'];
            var oldSpCode =
              oldSpCodeIdx !== undefined
                ? String(srcRow[oldSpCodeIdx] || '').trim().toUpperCase()
                : '';
            var oldSpNameIdx = oldHeaderIdx['subprojectname'];
            var oldSpName =
              oldSpNameIdx !== undefined
                ? String(srcRow[oldSpNameIdx] || '').trim().toLowerCase()
                : '';
            if (oldSpCode && subProjectCodeToId[oldSpCode]) {
              val = subProjectCodeToId[oldSpCode];
              backfilledIdsCount++;
            } else if (oldSpName && subProjectNameToId[oldSpName]) {
              val = subProjectNameToId[oldSpName];
              backfilledIdsCount++;
            } else if (sheetName === 'ContractPayments') {
              var payConIdx = oldHeaderIdx['contractid'];
              var payConId =
                payConIdx !== undefined
                  ? String(srcRow[payConIdx] || '').trim().toUpperCase()
                  : '';
              if (payConId && contractIdToSubProjectId[payConId]) {
                val = contractIdToSubProjectId[payConId];
                backfilledIdsCount++;
              }
            }
          }
        }

        if (isEmptyVal && colNorm === 'contractid' && sheetName === 'ContractsTCP') {
          if (contractRowIndexToId[dataIdx]) {
            val = contractRowIndexToId[dataIdx];
            backfilledIdsCount++;
          }
        }

        if (isEmptyVal && colNorm === 'paymentid' && sheetName === 'ContractPayments') {
          val = formatSeqId('PAY', nextPayNum++);
          backfilledIdsCount++;
        }

        // Projects fallback: if ProjectName was empty, preserve SiteName + UnitIdentifier gracefully
        if (
          sheetName === 'Projects' &&
          colNorm === 'projectname' &&
          isEmptyVal
        ) {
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

    // Rewrite sheet cleanly in one batch, guaranteeing sufficient column capacity first
    ensureSheetColumnCapacity(sheet, finalHeaders.length);
    sheet.clearContents();
    sheet
      .getRange(1, 1, remappedMatrix.length, finalHeaders.length)
      .setValues(remappedMatrix);
    sheet.getRange(1, 1, 1, finalHeaders.length).setFontWeight('bold');
    sheet.setFrozenRows(1);

    // Delete ALL unused trailing blank columns
    var trailingTrimmed = trimTrailingBlankColumns(sheet, finalHeaders.length);

    summary.push({
      sheetName: sheetName,
      rowsPreserved: dataRowsCount,
      removedColumns: removedColumns,
      addedColumns: addedColumns,
      preservedCustomColumns: preservedCustomColumns,
      deletedBlankColumns: interiorBlankColsDropped + trailingTrimmed,
      backfilledIdsCount: backfilledIdsCount,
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
          ensureSheetColumnCapacity(sheet, liveWidth);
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
      ensureSheetColumnCapacity(sheetToAppend, alignedAppend.width);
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
          ensureSheetColumnCapacity(item.sheet, item.width);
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
      ensureSheetColumnCapacity(updSheet, liveWidth);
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
      ensureSheetColumnCapacity(updSheet, alignedUpdate.width);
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
