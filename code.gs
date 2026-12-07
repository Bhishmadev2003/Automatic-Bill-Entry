const SPREADSHEET_ID = '1xa3CUjRjLYFRLzUAT5Gjwjdo1a-ubDo0RFJI2IceEPw';
const MASTER_SPREADSHEET_ID = '1xa3CUjRjLYFRLzUAT5Gjwjdo1a-ubDo0RFJI2IceEPw';
const ENTRY_SHEET_NAME = 'BILL ENTRY 1';
const MASTER_SHEET_NAME = 'Master';

// Bill Details viewer (read-only source)
const BILL_DETAILS_SPREADSHEET_ID = MASTER_SPREADSHEET_ID; // same backend (master) spreadsheet
const BILL_DETAILS_SHEET_NAME = ENTRY_SHEET_NAME; // tab shown in Bill Details
const BILL_DETAILS_CACHE_TTL = 21600;     // seconds (6 hours, the maximum; the trigger also refreshes it)
const BILL_DETAILS_CHUNK_BYTES = 85000;   // CacheService limit is 100KB per key

const ENTRY_HEADERS = [
  'SL.No.',
  'Bill/Invoice No.',
  'Supplier Name',
  'Item',
  'QTY',
  'AMOUNT',
  'Bill Date',
  'PROJECT',
  'TYPE OF BILL',
  'GST/NON-GST',
  'PO / WO No.',
  'TIMESTAMP',
  'Task Name',
  'Payment Terms(Lead Time)',
  'Point of Usage',
  'Legal Name(Optional)'
];

const REQUIRED_FIELDS = [
  'PO / WO No.',
  'Bill/Invoice No.',
  'Supplier Name',
  'Item',
  'AMOUNT',
  'Bill Date',
  'PROJECT',
  'TYPE OF BILL',
  'GST/NON-GST'
];

const MASTER_ALIASES = {
  supplierName: ['Supplier Name'],
  poBillNo: ['Bill/Invoice No.'],
  woNo: ['PO / WO No.', 'PO/WO No', 'WO No', 'PO No', 'PO NO./WO NO.'],
  taskName: ['Task Name'],
  paymentTerms: ['Payment Terms(Lead Time)', 'Payment Terms (lead Time)', 'Payment Terms (Lead Time)'],
  pointOfUsage: ['Point of Usage']
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Bill Entry')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ================= Form data (cached) ================= */

const FORM_CACHE_TTL = 1800;        // seconds
const FORM_CACHE_CHUNK = 90000;     // chars per cache key (limit is 100KB)

// Fast path: served from CacheService. The sheets are only read when the cache is empty.
function getFormData() {
  const cached = readFormDataCache_();
  if (cached) {
    return cached;
  }
  const data = buildFormData_();
  writeFormDataCache_(data);
  return data;
}

// Always reads the Master sheet again (ignores the cache) and refreshes the cache. Used by "Refresh lists".
function getFormDataFresh() {
  const data = buildFormData_();
  writeFormDataCache_(data);
  return data;
}

function readFormDataCache_() {
  try {
    const cache = CacheService.getScriptCache();
    const count = Number(cache.get('fd_count'));
    if (!count) {
      return null;
    }
    const keys = [];
    for (let i = 0; i < count; i += 1) {
      keys.push('fd_' + i);
    }
    const got = cache.getAll(keys);
    let json = '';
    for (let i = 0; i < count; i += 1) {
      if (!got[keys[i]]) {
        return null;
      }
      json += got[keys[i]];
    }
    return JSON.parse(json);
  } catch (e) {
    return null;
  }
}

function writeFormDataCache_(data) {
  try {
    const cache = CacheService.getScriptCache();
    const json = JSON.stringify(data);
    const batch = {};
    let count = 0;
    for (let start = 0; start < json.length; start += FORM_CACHE_CHUNK) {
      batch['fd_' + count] = json.substring(start, start + FORM_CACHE_CHUNK);
      count += 1;
    }
    cache.putAll(batch, FORM_CACHE_TTL);
    cache.put('fd_count', String(count), FORM_CACHE_TTL); // count last
  } catch (e) {
    console.error('Form data cache write failed: ' + e);
  }
}

// Run by the time trigger so the cache is always warm.
function refreshFormDataCache() {
  writeFormDataCache_(buildFormData_());
}

function buildFormData_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const masterSs = SpreadsheetApp.openById(MASTER_SPREADSHEET_ID);
  const entrySheet = getSheet_(ss, ENTRY_SHEET_NAME);
  const masterSheet = getSheet_(masterSs, MASTER_SHEET_NAME);
  const entryHeaderInfo = findHeaderRow_(entrySheet, ['SL.No.']);
  const masterHeaderInfo = findHeaderRowAny_(masterSheet, MASTER_ALIASES.woNo.concat(MASTER_ALIASES.supplierName));

  const entryHeaders = normalizeEntryHeaders_(entryHeaderInfo.headers);
  const masterRows = getMasterRows_(masterSheet, masterHeaderInfo);

  return {
    fields: ENTRY_HEADERS,
    requiredFields: REQUIRED_FIELDS,
    options: {
      poBillNo: getBillNoOptions_(entrySheet, entryHeaderInfo),
      supplierName: uniqueFromObjects_(masterRows, 'supplierName'),
      woNo: uniqueFromObjects_(masterRows, 'woNo'),
      project: mergeUnique_(
        ['O126', 'AVAASA', 'Cossipore', 'Anantaa', 'Amritaya', 'OC', 'OR', 'HO', 'Narendrapur', 'Others', 'NEW TOWN', 'TITAGARH'],
        getUniqueColumnValues_(entrySheet, entryHeaderInfo, ['PROJECT'])
      ),
      typeOfBill: mergeUnique_(
        ['SITE-CONTRACTOR', 'MATERIAL', 'HO', 'Accounts', 'Marketing'],
        getUniqueColumnValues_(entrySheet, entryHeaderInfo, ['TYPE OF BILL'])
      ),
      gstNonGst: mergeUnique_(
        ['GST', 'NON-GST'],
        getUniqueColumnValues_(entrySheet, entryHeaderInfo, ['GST/NON-GST'])
      ),
      taskName: uniqueFromObjects_(masterRows, 'taskName'),
      paymentTerms: uniqueFromObjects_(masterRows, 'paymentTerms'),
      pointOfUsage: uniqueFromObjects_(masterRows, 'pointOfUsage')
    },
    masterRows,
    entryHeaders
  };
}

/* ================= Bill Details (cached) ================= */

// Read-only, paged. offset counts from the NEWEST row (0 = newest).
// Served from CacheService; the sheet is only read when the cache is empty.
function getBillDetailsPage(offset, limit) {
  offset = Math.max(Number(offset) || 0, 0);
  limit = Math.min(Math.max(Number(limit) || 300, 1), 3000);

  let meta = readBillDetailsMeta_();
  let memChunks = null;
  if (!meta) {
    const built = buildBillDetailsCache_();
    meta = built.meta;
    memChunks = built.chunks;
  }

  let result = sliceBillDetails_(meta, memChunks, offset, limit);
  if (!result) {
    // a chunk was evicted from cache: rebuild once and retry
    const built = buildBillDetailsCache_();
    result = sliceBillDetails_(built.meta, built.chunks, offset, limit);
  }
  return result || { headers: [], rows: [], total: 0, nextOffset: offset, hasMore: false };
}

function sliceBillDetails_(meta, memChunks, offset, limit) {
  if (!meta.total || offset >= meta.total) {
    return { headers: meta.headers, rows: [], total: meta.total, nextOffset: offset, hasMore: false };
  }

  // find chunk that contains `offset`
  let startIdx = 0;
  let startOffset = 0;
  while (startIdx < meta.counts.length && startOffset + meta.counts[startIdx] <= offset) {
    startOffset += meta.counts[startIdx];
    startIdx += 1;
  }

  // collect whole chunks until we have at least `limit` rows
  const idxs = [];
  let gathered = 0;
  for (let i = startIdx; i < meta.counts.length && gathered < limit; i += 1) {
    idxs.push(i);
    gathered += meta.counts[i];
  }

  let chunkData = {};
  if (memChunks) {
    idxs.forEach((i) => { chunkData[i] = memChunks[i]; });
  } else {
    const keys = idxs.map((i) => billChunkKey_(meta.ver, i));
    const got = CacheService.getScriptCache().getAll(keys);
    for (let k = 0; k < idxs.length; k += 1) {
      const raw = got[keys[k]];
      if (!raw) {
        return null;
      }
      chunkData[idxs[k]] = JSON.parse(raw);
    }
  }

  let rows = [];
  idxs.forEach((i) => { rows = rows.concat(chunkData[i]); });
  const skip = offset - startOffset;
  if (skip > 0) {
    rows = rows.slice(skip);
  }
  const nextOffset = offset + rows.length;
  return {
    headers: meta.headers,
    rows: rows,
    total: meta.total,
    nextOffset: nextOffset,
    hasMore: nextOffset < meta.total
  };
}

function billChunkKey_(ver, index) {
  return 'bd_c_' + ver + '_' + index;
}

function readBillDetailsMeta_() {
  const raw = CacheService.getScriptCache().get('bd_meta');
  if (!raw) {
    return null;
  }
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

// Reads the whole sheet ONCE and stores it in the cache as ~85KB chunks (newest first).
function buildBillDetailsCache_() {
  // The list now reads the main backend sheet (BILL ENTRY 1) directly.
  const sheet = getSheet_(SpreadsheetApp.openById(BILL_DETAILS_SPREADSHEET_ID), BILL_DETAILS_SHEET_NAME);
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);

  // locate header row (contains "SL.No."), fall back to row 1
  const scanRows = Math.min(Math.max(lastRow, 1), 25);
  const top = sheet.getRange(1, 1, scanRows, lastCol).getDisplayValues();
  let headerRow = 1;
  for (let i = 0; i < top.length; i += 1) {
    if (top[i].some((v) => normalizeLabel_(v) === 'slno')) {
      headerRow = i + 1;
      break;
    }
  }

  const colIndexes = [];
  const headers = [];
  top[headerRow - 1].forEach((h, idx) => {
    const name = cleanValue_(h);
    if (name) {
      colIndexes.push(idx);
      headers.push(name);
    }
  });
  const maxCol = colIndexes.length ? colIndexes[colIndexes.length - 1] + 1 : 1;

  const ver = String(Date.now());
  const chunks = [];
  const counts = [];
  let total = 0;

  if (lastRow > headerRow) {
    const values = sheet
      .getRange(headerRow + 1, 1, lastRow - headerRow, maxCol)
      .getDisplayValues();

    let buf = [];
    let size = 0;
    for (let r = values.length - 1; r >= 0; r -= 1) { // newest first
      const picked = colIndexes.map((c) => String(values[r][c] == null ? '' : values[r][c]).trim());
      if (!picked.some((v) => v !== '')) {
        continue;
      }
      const len = JSON.stringify(picked).length + 1;
      if (buf.length && size + len > BILL_DETAILS_CHUNK_BYTES) {
        chunks.push(buf);
        counts.push(buf.length);
        buf = [];
        size = 0;
      }
      buf.push(picked);
      size += len;
      total += 1;
    }
    if (buf.length) {
      chunks.push(buf);
      counts.push(buf.length);
    }
  }

  const meta = { ver: ver, headers: headers, total: total, counts: counts };

  // write to cache (best effort: if it fails we still return data from memory)
  try {
    const cache = CacheService.getScriptCache();
    for (let start = 0; start < chunks.length; start += 10) {
      const batch = {};
      for (let i = start; i < Math.min(start + 10, chunks.length); i += 1) {
        batch[billChunkKey_(ver, i)] = JSON.stringify(chunks[i]);
      }
      cache.putAll(batch, BILL_DETAILS_CACHE_TTL);
    }
    cache.put('bd_meta', JSON.stringify(meta), BILL_DETAILS_CACHE_TTL); // meta last
  } catch (e) {
    console.error('Bill Details cache write failed: ' + e);
  }

  return { meta: meta, chunks: chunks };
}

// Run this on a time trigger so the cache is always warm (see setupBillDetailsTrigger).
function refreshBillDetailsCache() {
  buildBillDetailsCache_();
}

// Run ONCE from the editor: creates a trigger that refreshes the cache every 5 minutes.
function setupBillDetailsTrigger() {
  ScriptApp.getProjectTriggers().forEach((t) => {
    const fn = t.getHandlerFunction();
    if (fn === 'refreshBillDetailsCache' || fn === 'refreshFormDataCache') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('refreshBillDetailsCache').timeBased().everyMinutes(5).create();
  ScriptApp.newTrigger('refreshFormDataCache').timeBased().everyMinutes(10).create();
  refreshBillDetailsCache();
  refreshFormDataCache();
}

function getSheetByGid_(ss, gid) {
  const sheet = ss.getSheets().filter((s) => s.getSheetId() === gid)[0];
  if (!sheet) {
    throw new Error('Bill Details sheet (gid ' + gid + ') not found.');
  }
  return sheet;
}

/* ================= Bill entry (unchanged) ================= */

function submitBill(payload) {
  if (!payload || typeof payload !== 'object') {
    throw new Error('No form data received.');
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = getSheet_(ss, ENTRY_SHEET_NAME);
  const headerInfo = findHeaderRow_(sheet, ['SL.No.']);
  const sheetHeaders = normalizeEntryHeaders_(headerInfo.headers);
  validateRequired_(payload);

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const serialNumber = getNextSerial_(sheet, headerInfo);
    const timestamp = new Date();
    const valuesByHeader = {};

    ENTRY_HEADERS.forEach((header) => {
      valuesByHeader[header] = cleanValue_(payload[header]);
    });

    valuesByHeader['SL.No.'] = serialNumber;
    valuesByHeader['TIMESTAMP'] = timestamp;
    valuesByHeader['QTY'] = 1; // always 1
    valuesByHeader['AMOUNT'] = toNumber_(valuesByHeader['AMOUNT'], 'AMOUNT');
    valuesByHeader['Bill Date'] = toDate_(valuesByHeader['Bill Date'], 'Bill Date');

    const row = sheetHeaders.map((header) => {
      const canonicalHeader = canonicalEntryHeader_(header);
      return Object.prototype.hasOwnProperty.call(valuesByHeader, canonicalHeader)
        ? valuesByHeader[canonicalHeader]
        : '';
    });

    sheet.appendRow(row);
    return {
      ok: true,
      serialNumber,
      message: `Saved bill entry SL.No. ${serialNumber}.`
    };
  } finally {
    lock.releaseLock();
  }
}

function getSheet_(ss, sheetName) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Sheet not found: ${sheetName}`);
  }
  return sheet;
}

function findHeaderRow_(sheet, requiredLabels) {
  const maxRows = Math.min(Math.max(sheet.getLastRow(), 1), 25);
  const maxCols = Math.max(sheet.getLastColumn(), 1);
  const rows = sheet.getRange(1, 1, maxRows, maxCols).getDisplayValues();
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex].map((value) => String(value || '').trim());
    const compact = row.map(normalizeLabel_);
    const found = requiredLabels.every((label) => compact.includes(normalizeLabel_(label)));
    if (found) {
      return {
        rowNumber: rowIndex + 1,
        headers: row
      };
    }
  }
  throw new Error(`Header row not found in sheet "${sheet.getName()}".`);
}

function findHeaderRowAny_(sheet, anyLabels) {
  const maxRows = Math.min(Math.max(sheet.getLastRow(), 1), 25);
  const maxCols = Math.max(sheet.getLastColumn(), 1);
  const rows = sheet.getRange(1, 1, maxRows, maxCols).getDisplayValues();
  const wanted = anyLabels.map(normalizeLabel_);
  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    const row = rows[rowIndex].map((value) => String(value || '').trim());
    const compact = row.map(normalizeLabel_);
    if (wanted.some((label) => compact.includes(label))) {
      return { rowNumber: rowIndex + 1, headers: row };
    }
  }
  throw new Error(`Header row not found in sheet "${sheet.getName()}".`);
}

function normalizeEntryHeaders_(headers) {
  return headers
    .map((header) => canonicalEntryHeader_(String(header || '').trim()))
    .filter((header) => header !== '');
}

function canonicalEntryHeader_(header) {
  const normalized = normalizeLabel_(header);
  const aliases = {
    'slno': 'SL.No.',
    'ponobillno': 'Bill/Invoice No.',
    'billinvoiceno': 'Bill/Invoice No.',
    'vendorname': 'Supplier Name',
    'suppliername': 'Supplier Name',
    'item': 'Item',
    'qty': 'QTY',
    'amount': 'AMOUNT',
    'billdate': 'Bill Date',
    'project': 'PROJECT',
    'typeofbill': 'TYPE OF BILL',
    'gstnongst': 'GST/NON-GST',
    'wono': 'PO / WO No.',
    'powono': 'PO / WO No.',
    'powonumber': 'PO / WO No.',
    'timestamp': 'TIMESTAMP',
    'taskname': 'Task Name',
    'paymenttermsleadtime': 'Payment Terms(Lead Time)',
    'pointofusage': 'Point of Usage',
    'legalnameoptional': 'Legal Name(Optional)'
  };
  return aliases[normalized] || header;
}

function normalizeLabel_(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function getMasterRows_(sheet, headerInfo) {
  const headers = headerInfo.headers;
  const supplierIndex = findColumnIndexOptional_(headers, MASTER_ALIASES.supplierName);
  const poBillIndex = findColumnIndexOptional_(headers, MASTER_ALIASES.poBillNo);
  const woIndex = findColumnIndexOptional_(headers, MASTER_ALIASES.woNo);
  const taskIndex = findColumnIndexOptional_(headers, MASTER_ALIASES.taskName);
  const termsIndex = findColumnIndexOptional_(headers, MASTER_ALIASES.paymentTerms);
  const pointIndex = findColumnIndexOptional_(headers, MASTER_ALIASES.pointOfUsage);
  const lastRow = sheet.getLastRow();
  if (lastRow <= headerInfo.rowNumber) {
    return [];
  }

  const values = sheet
    .getRange(headerInfo.rowNumber + 1, 1, lastRow - headerInfo.rowNumber, sheet.getLastColumn())
    .getDisplayValues();

  const rows = [];
  values.forEach((row) => {
    const supplierName = getOptionalCell_(row, supplierIndex);
    const poBillNo = getOptionalCell_(row, poBillIndex);
    const woNo = getOptionalCell_(row, woIndex);
    const taskName = getOptionalCell_(row, taskIndex);
    const paymentTerms = getOptionalCell_(row, termsIndex);
    const pointOfUsage = getOptionalCell_(row, pointIndex);
    if (supplierName || poBillNo || woNo || taskName || paymentTerms || pointOfUsage) {
      rows.push({ supplierName, poBillNo, woNo, taskName, paymentTerms, pointOfUsage });
    }
  });
  return rows;
}

function findColumnIndex_(headers, aliases) {
  const normalizedHeaders = headers.map(normalizeLabel_);
  for (let index = 0; index < aliases.length; index += 1) {
    const matchIndex = normalizedHeaders.indexOf(normalizeLabel_(aliases[index]));
    if (matchIndex !== -1) {
      return matchIndex;
    }
  }
  throw new Error(`Required column not found. Tried: ${aliases.join(', ')}`);
}

function findColumnIndexOptional_(headers, aliases) {
  const normalizedHeaders = headers.map(normalizeLabel_);
  for (let index = 0; index < aliases.length; index += 1) {
    const matchIndex = normalizedHeaders.indexOf(normalizeLabel_(aliases[index]));
    if (matchIndex !== -1) {
      return matchIndex;
    }
  }
  return -1;
}

function getOptionalCell_(row, index) {
  if (index < 0) {
    return '';
  }
  return cleanValue_(row[index]);
}

// Reads every Bill/Invoice No. from BILL ENTRY 1.
// Covers both the "PO NO./Bill No." and "Bill/Invoice No." header names,
// and returns all unique values (no cap).
function getBillNoOptions_(sheet, headerInfo) {
  const targets = ['ponobillno', 'billinvoiceno'];
  const columnIndexes = [];
  headerInfo.headers.forEach((header, index) => {
    if (targets.indexOf(normalizeLabel_(header)) !== -1) {
      columnIndexes.push(index);
    }
  });
  const lastRow = sheet.getLastRow();
  if (!columnIndexes.length || lastRow <= headerInfo.rowNumber) {
    return [];
  }

  const all = [];
  columnIndexes.forEach((index) => {
    sheet
      .getRange(headerInfo.rowNumber + 1, index + 1, lastRow - headerInfo.rowNumber, 1)
      .getDisplayValues()
      .forEach((row) => all.push(cleanValue_(row[0])));
  });
  return uniqueValues_(all);
}

function getUniqueColumnValues_(sheet, headerInfo, aliases) {
  const columnIndex = findColumnIndex_(headerInfo.headers, aliases);
  const lastRow = sheet.getLastRow();
  if (lastRow <= headerInfo.rowNumber) {
    return [];
  }
  const values = sheet
    .getRange(headerInfo.rowNumber + 1, columnIndex + 1, lastRow - headerInfo.rowNumber, 1)
    .getDisplayValues()
    .map((row) => cleanValue_(row[0]));
  return uniqueValues_(values).slice(0, 600);
}

function getUniqueColumnValuesOptional_(sheet, headerInfo, aliases) {
  const columnIndex = findColumnIndexOptional_(headerInfo.headers, aliases);
  if (columnIndex < 0) {
    return [];
  }
  const lastRow = sheet.getLastRow();
  if (lastRow <= headerInfo.rowNumber) {
    return [];
  }
  const values = sheet
    .getRange(headerInfo.rowNumber + 1, columnIndex + 1, lastRow - headerInfo.rowNumber, 1)
    .getDisplayValues()
    .map((row) => cleanValue_(row[0]));
  return uniqueValues_(values);
}

function uniqueFromObjects_(rows, key) {
  return uniqueValues_(rows.map((row) => row[key]));
}

function mergeUnique_(first, second) {
  return uniqueValues_([].concat(first || [], second || []));
}

function uniqueValues_(values) {
  const seen = {};
  const result = [];
  values.forEach((value) => {
    const cleaned = cleanValue_(value);
    const key = cleaned.toLowerCase();
    if (cleaned && !seen[key]) {
      seen[key] = true;
      result.push(cleaned);
    }
  });
  return result.sort((a, b) => a.localeCompare(b));
}

function validateRequired_(payload) {
  const missing = [];
  REQUIRED_FIELDS.forEach((field) => {
    if (!cleanValue_(payload[field])) {
      missing.push(field === 'Bill/Invoice No.' ? 'Bill/ Invoice No.' : (field === 'PO / WO No.' ? 'PO./WO. No.' : field));
    }
  });
  if (missing.length) {
    throw new Error(`Please fill required fields: ${missing.join(', ')}`);
  }
}

// Last numeric SL.No. in a column of display values, scanning from the bottom (0 if none).
function getNextSerial_(sheet, headerInfo) {
  const serialIndex = findColumnIndex_(headerInfo.headers, ['SL.No.']);
  const lastRow = sheet.getLastRow();
  if (lastRow <= headerInfo.rowNumber) {
    return 1;
  }
  const values = sheet
    .getRange(headerInfo.rowNumber + 1, serialIndex + 1, lastRow - headerInfo.rowNumber, 1)
    .getDisplayValues();

  let maxSerial = 0;
  values.forEach((row) => {
    const serial = Number(String(row[0] || '').replace(/,/g, ''));
    if (!Number.isNaN(serial) && serial > maxSerial) {
      maxSerial = serial;
    }
  });
  return maxSerial + 1;
}

function cleanValue_(value) {
  return String(value == null ? '' : value).replace(/\s+/g, ' ').trim();
}

function toNumber_(value, label) {
  const cleaned = cleanValue_(value).replace(/,/g, '');
  const number = Number(cleaned);
  if (Number.isNaN(number)) {
    throw new Error(`${label} must be a number.`);
  }
  return number;
}

function toDate_(value, label) {
  if (Object.prototype.toString.call(value) === '[object Date]' && !Number.isNaN(value.getTime())) {
    return value;
  }
  const cleaned = cleanValue_(value);
  const iso = cleaned.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) {
    return new Date(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]));
  }
  const indian = cleaned.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (indian) {
    const year = Number(indian[3].length === 2 ? `20${indian[3]}` : indian[3]);
    return new Date(year, Number(indian[2]) - 1, Number(indian[1]));
  }
  throw new Error(`${label} must be a valid date.`);
}

/* ================= Edit a saved bill ================= */

// Edits are saved in BILL ENTRY 1 (Bill Details is fed from it). The Bill Details spreadsheet is opened only when the
// row is not found in BILL ENTRY 1 (older entries), which keeps saving fast. Set to true to always update both.
const UPDATE_BILL_DETAILS_SHEET = false;

// Fields that can be edited from the Bill Details window (matched by normalized header name).
const EDITABLE_BILL_FIELDS = [
  'ponobillno', 'billinvoiceno', 'vendorname', 'suppliername', 'item', 'qty', 'amount',
  'billdate', 'project', 'typeofbill', 'gstnongst', 'wono', 'powono', 'powonumber', 'legalnameoptional'
];

// Finds the row with this SL.No. in a sheet that has a "SL.No." header.
// Fast: only the top rows are read, then the sheet's own search finds the number (no 9000-row read).
function findRowBySerial_(sheet, serial) {
  const lastRow = sheet.getLastRow();
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  if (lastRow < 2) {
    return null;
  }
  const top = sheet.getRange(1, 1, Math.min(lastRow, 25), lastCol).getDisplayValues();
  let headerRow = 0;
  let serialCol = -1;
  for (let i = 0; i < top.length && serialCol < 0; i += 1) {
    for (let c = 0; c < top[i].length; c += 1) {
      if (normalizeLabel_(top[i][c]) === 'slno') {
        headerRow = i + 1;
        serialCol = c;
        break;
      }
    }
  }
  if (serialCol < 0 || lastRow <= headerRow) {
    return null;
  }
  const hits = sheet
    .getRange(headerRow + 1, serialCol + 1, lastRow - headerRow, 1)
    .createTextFinder(serial)
    .matchEntireCell(true)
    .findAll();
  if (!hits.length) {
    return null;
  }
  return { rowNumber: hits[hits.length - 1].getRow(), headers: top[headerRow - 1], lastCol: lastCol };
}

// Writes the changed fields into one row of a sheet. Cells that hold a formula are never overwritten.
// Returns the number of cells written, or -1 when the row was not found.
function writeBillChanges_(sheet, serial, clean) {
  const found = findRowBySerial_(sheet, serial);
  if (!found) {
    return -1;
  }
  const formulas = sheet.getRange(found.rowNumber, 1, 1, found.lastCol).getFormulas()[0];   // one read for all cells
  let written = 0;
  Object.keys(clean).forEach((key) => {
    const idx = found.headers.findIndex((h) => {
      const n = normalizeLabel_(h);
      return n === key || (key === 'ponobillno' && n === 'billinvoiceno') || (key === 'billinvoiceno' && n === 'ponobillno') ||
        (key === 'vendorname' && n === 'suppliername') || (key === 'suppliername' && n === 'vendorname') ||
        (key === 'wono' && n === 'powono') || (key === 'powono' && n === 'wono');
    });
    if (idx < 0 || formulas[idx]) {
      return;
    }
    sheet.getRange(found.rowNumber, idx + 1).setValue(clean[key]);
    written += 1;
  });
  return written;
}

// changes: { "<header name as shown in Bill Details>": "new value", ... }
function updateBill(serial, changes) {
  serial = String(serial == null ? '' : serial).replace(/,/g, '').trim();
  if (!serial) {
    throw new Error('SL.No. is missing, so this entry cannot be updated.');
  }
  if (!changes || typeof changes !== 'object') {
    throw new Error('Nothing to update.');
  }
  const clean = {};
  Object.keys(changes).forEach((header) => {
    const key = normalizeLabel_(header);
    if (EDITABLE_BILL_FIELDS.indexOf(key) === -1) {
      return;
    }
    let value = cleanValue_(changes[header]);
    if (key === 'amount') {
      value = toNumber_(value, 'AMOUNT');
    } else if (key === 'qty') {
      value = toNumber_(value, 'QTY');
    } else if (key === 'billdate') {
      value = toDate_(value, 'Bill Date');
    } else if ((key === 'ponobillno' || key === 'billinvoiceno' || key === 'vendorname' || key === 'suppliername' ||
      key === 'item' || key === 'project' || key === 'typeofbill' || key === 'gstnongst') && !value) {
      throw new Error(header + ' cannot be empty.');
    }
    clean[key] = value;
  });
  if (!Object.keys(clean).length) {
    throw new Error('Nothing to update.');
  }

  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    const updated = [];
    // 1) the entry sheet the app saves into
    const entry = getSheet_(SpreadsheetApp.openById(SPREADSHEET_ID), ENTRY_SHEET_NAME);
    if (writeBillChanges_(entry, serial, clean) > 0) {
      updated.push(ENTRY_SHEET_NAME);
    }
    if (!updated.length) {
      throw new Error('SL.No. ' + serial + ' could not be updated: the row was not found, or its cells are formulas (edit the source sheet instead).');
    }
    // the cached Bill Details list is NOT cleared (that made the next load slow); the 5-minute trigger refreshes it
    return { ok: true, updated: updated, message: 'Updated SL.No. ' + serial + ' in: ' + updated.join(', ') + '.' };
  } finally {
    lock.releaseLock();
  }
}

/* ================= AI bill reader (Upload PDF) ================= */

// One-time setup: Project Settings > Script properties > add OPENAI_API_KEY.
// The key is never stored in the code or sent to the browser.
const OPENAI_MODEL = 'gpt-4.1-mini';  // about 6x cheaper than 'gpt-4o'. If accuracy is not good enough, change back to 'gpt-4o' and the prices below to 2.5 / 10
const OPENAI_URL = 'https://api.openai.com/v1/chat/completions';
const BILL_READ_MAX_PAGES = 4;

// Which AI reads the bills: 'gemini' (has a free tier) or 'openai'.
// Add the matching key in Project Settings > Script properties: GEMINI_API_KEY and/or OPENAI_API_KEY.
const AI_PROVIDER = 'openai';
const AI_FALLBACK_TO_OTHER = false;       // OpenAI only (Gemini is switched off)
const GEMINI_MODEL = 'gemini-3.8-flash';  // gemini-2.5-flash is closed to new users; fallbacks to try: gemini-3.5-flash, gemini-3.1-flash-lite
const GEMINI_FREE_TIER = true;            // true = cost shown as 0. Set false if the project has billing enabled
const GEMINI_PRICE_PER_M_INPUT_USD = 0.3;   // only used when GEMINI_FREE_TIER is false (check the Gemini pricing page)
const GEMINI_PRICE_PER_M_OUTPUT_USD = 2.5;  // only used when GEMINI_FREE_TIER is false

// Cost tracking. Set these to match your OpenAI price list and exchange rate.
const OPENAI_PRICE_PER_M_INPUT_USD = 0.4;    // USD per 1M input tokens (gpt-4.1-mini; gpt-4o is 2.5)
const OPENAI_PRICE_PER_M_OUTPUT_USD = 1.6;   // USD per 1M output tokens (gpt-4.1-mini; gpt-4o is 10)
const USD_TO_INR = 88;                       // used to show the cost in rupees
const COST_SHEET_NAME = 'AI COST LOG';       // created automatically; one row per bill read
const COST_HEADERS = [
  'TIMESTAMP', 'USER', 'FILE NAME', 'PO NO./Bill No.', 'Supplier Name', 'PAGES',
  'INPUT TOKENS', 'OUTPUT TOKENS', 'COST (USD)', 'COST (INR)', 'MODEL'
];

const BILL_READ_PROMPT = [
  'You are reading a scanned Indian purchase bill / tax invoice. The buyer is OSWAL (Oswal Properties Pvt Ltd); the supplier is the OTHER company.',
  'Extract the fields below. Return ONLY a JSON object:',
  '{"po_no":{"value":"...","confidence":0.0},"po_candidates":["..."],"bill_no":{...},"supplier":{...},"legal_name":{...},"bill_date":{...},"item":{...},"amount":{...},"gst":{...}}',
  'Each field is {"value": string or null, "confidence": number 0 to 1}. If a field is missing or unreadable use {"value": null, "confidence": 0}. Never guess.',
  '',
  'Rules:',
  '- bill_no: the invoice / bill number of this bill ("Invoice No.", "Bill No."; on contractor invoices it is the value written next to "INVOICE NO." at the top, for example ORB/SB-02/26-27). Read every letter and digit carefully. It is NOT the Delivery Note, Supplier\'s Ref, Despatch Document No. or any other reference.',
  '- po_no: the BUYER\'S purchase order / work order number. It is labelled "Buyer\'s Order No.", "PO No.", "P.O. No.", "Order No.", "WO No.", "W.O.NO.", "W.O. No.", "Work Order No.", "Your Order No." or similar, and may sit in a header box, the Party Detail / Project Detail box, or near the totals. On contractor invoices it is the "W.O. No." inside the "PROJECT DETAILS" box (for example ORBPLWO/981/2026); the "W.O. Date" below it is not part of the number. It is NOT the invoice number, Delivery Note, Supplier\'s Ref, Despatch Document No., vehicle number or handwritten note. Copy every character exactly (slashes, dashes, letters). If a revision or date follows it (for example "ORBLWO/753/2025,REV-1, DATE : 31.12.2025"), po_no is the number including the revision part but NOT the word DATE or the date after it.',
  '- po_candidates: a list of up to 5 alternative forms or other reference numbers. FIRST add the same work order / PO number WITHOUT its revision and date part (for example "ORBLWO/753/2025"). Then add any other order / reference numbers printed on the bill (Other Reference(s), Supplier\'s Ref, order numbers in the item table). Never include the invoice number. Empty list if none.',
  '- supplier: the seller / vendor name at the top of the bill, without "M/S". On contractor invoices it is the Name under "FIRM DETAILS" or "COMPANY DETAIL". Never the buyer: the "PARTY DETAILS" box (Oswal Residential Buildings, Oswal Properties) is the buyer.',
  '- legal_name: the registered legal name only if it is printed and different from the supplier name; otherwise null.',
  '- bill_date: the date of the invoice itself (the "Dated" next to Invoice No.), format YYYY-MM-DD. Indian bills write dates day first: 19-11-2026 means 19 November 2026, so the answer is 2026-11-19. NOT the order date, delivery date, or any handwritten / stamped date.',
  '- item: one short line (max 150 characters) describing the goods or services. For contractor / running-account bills describe the work and add the RA bill number and block if printed (for example "Electrical work, RA-2, Block BLK-4").',
  '- amount: the final payable grand total after tax and rounding, as a plain number with no symbols or commas. On contractor invoices use the Grand Total / Total Invoice Amount / Net Payable of THIS bill (for running-account bills never the cumulative, previous or work-order value).',
  '- gst: "GST" only if a GSTIN of the SELLER is printed (in the seller / firm / company details). Ignore the buyer GSTIN: the Oswal GSTIN in "PARTY DETAILS" (for example 19AAECO6775B1Z9) does not count. If the seller shows only a PAN and no GSTIN, answer "NON-GST".'
].join('\n');

// images: array of base64 JPEG strings (no "data:" prefix), one per page.
// Called from the browser for each uploaded PDF. Uses the provider set in AI_PROVIDER first and,
// if AI_FALLBACK_TO_OTHER is true and the other key exists, tries the other provider when the first one fails
// (for example when the Gemini free quota is used up).
function extractBillFromImages(images, fileName) {
  if (!images || !images.length) {
    throw new Error('No pages received from the PDF.');
  }
  const pages = Math.min(images.length, BILL_READ_MAX_PAGES);
  const props = PropertiesService.getScriptProperties();
  const order = AI_PROVIDER === 'openai' ? ['openai', 'gemini'] : ['gemini', 'openai'];
  let lastError = null;
  const notes = [];   // why the first provider was not used (shown to the user)

  for (let i = 0; i < order.length; i += 1) {
    if (i > 0 && !AI_FALLBACK_TO_OTHER) {
      break;
    }
    const provider = order[i];
    const keyName = provider === 'gemini' ? 'GEMINI_API_KEY' : 'OPENAI_API_KEY';
    const apiKey = props.getProperty(keyName);
    if (!apiKey) {
      if (i === 0) {
        lastError = new Error(keyName + ' is not set. Add it in Project Settings > Script properties.');
        notes.push(keyName + ' is not set');
      }
      continue;
    }
    try {
      const raw = provider === 'gemini' ? callGemini_(images, apiKey) : callOpenAi_(images, apiKey);
      const cost = computeReadCost_(provider, raw);
      let parsed = null;
      try {
        parsed = JSON.parse(String(raw.text).replace(/```json|```/g, '').trim());
      } catch (e) {
        parsed = null;
      }
      if (!parsed || typeof parsed !== 'object') {
        // the call was still counted, so it is logged
        logBillReadCost_(fileName, pages, cost, '', '');
        lastError = new Error('The AI reader returned an unreadable answer. Please retry.');
        notes.push(provider + ': unreadable answer');
        continue;
      }
      const result = sanitizeBillRead_(parsed);
      result.cost = cost;
      result.note = notes.join(' | ');
      logBillReadCost_(fileName, pages, cost, result.bill_no.value || '', result.supplier.value || '');
      return result;
    } catch (e) {
      lastError = e;
      notes.push(provider + ': ' + String(e && e.message ? e.message : e).substring(0, 160));
    }
  }
  throw lastError || new Error('No AI key is set. Add GEMINI_API_KEY or OPENAI_API_KEY in Script properties.');
}

function callOpenAi_(images, apiKey) {
  const content = [{ type: 'text', text: BILL_READ_PROMPT }];
  images.slice(0, BILL_READ_MAX_PAGES).forEach((b64) => {
    content.push({
      type: 'image_url',
      image_url: { url: 'data:image/jpeg;base64,' + b64, detail: 'high' }
    });
  });
  const response = UrlFetchApp.fetch(OPENAI_URL, {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      model: OPENAI_MODEL,
      messages: [{ role: 'user', content: content }],
      response_format: { type: 'json_object' },
      temperature: 0,
      max_tokens: 1200
    })
  });
  const code = response.getResponseCode();
  const bodyText = response.getContentText();
  if (code !== 200) {
    let detail = bodyText.substring(0, 200);
    try {
      detail = JSON.parse(bodyText).error.message || detail;
    } catch (e) { /* keep raw text */ }
    throw new Error('OpenAI failed (HTTP ' + code + '): ' + detail);
  }
  const body = JSON.parse(bodyText);
  const usage = body.usage || {};
  return {
    text: body.choices[0].message.content,
    inputTokens: Number(usage.prompt_tokens) || 0,
    outputTokens: Number(usage.completion_tokens) || 0,
    model: OPENAI_MODEL
  };
}

function callGemini_(images, apiKey) {
  const parts = [{ text: BILL_READ_PROMPT }];
  images.slice(0, BILL_READ_MAX_PAGES).forEach((b64) => {
    parts.push({ inline_data: { mime_type: 'image/jpeg', data: b64 } });
  });
  const generationConfig = {
    temperature: 0,
    responseMimeType: 'application/json',
    maxOutputTokens: 2048
  };
  if (/2\.5-flash/.test(GEMINI_MODEL)) {
    generationConfig.thinkingConfig = { thinkingBudget: 0 }; // faster, no extra tokens
  }
  const response = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models/' + GEMINI_MODEL + ':generateContent',
    {
      method: 'post',
      contentType: 'application/json',
      headers: { 'x-goog-api-key': apiKey },
      muteHttpExceptions: true,
      payload: JSON.stringify({
        contents: [{ role: 'user', parts: parts }],
        generationConfig: generationConfig
      })
    }
  );
  const code = response.getResponseCode();
  const bodyText = response.getContentText();
  if (code !== 200) {
    let detail = bodyText.substring(0, 200);
    try {
      detail = JSON.parse(bodyText).error.message || detail;
    } catch (e) { /* keep raw text */ }
    throw new Error('Gemini failed (HTTP ' + code + '): ' + detail);
  }
  const body = JSON.parse(bodyText);
  const candidate = body.candidates && body.candidates[0];
  const text = candidate && candidate.content && candidate.content.parts
    ? candidate.content.parts.map((p) => p.text || '').join('')
    : '';
  if (!text) {
    throw new Error('Gemini returned no answer (' + ((candidate && candidate.finishReason) || 'empty') + ').');
  }
  const usage = body.usageMetadata || {};
  return {
    text: text,
    inputTokens: Number(usage.promptTokenCount) || 0,
    outputTokens: (Number(usage.candidatesTokenCount) || 0) + (Number(usage.thoughtsTokenCount) || 0),
    model: GEMINI_MODEL
  };
}

function computeReadCost_(provider, raw) {
  const inputTokens = Number(raw.inputTokens) || 0;
  const outputTokens = Number(raw.outputTokens) || 0;
  let usd;
  let free = false;
  if (provider === 'gemini') {
    free = GEMINI_FREE_TIER;
    usd = free ? 0 : (inputTokens / 1000000) * GEMINI_PRICE_PER_M_INPUT_USD +
      (outputTokens / 1000000) * GEMINI_PRICE_PER_M_OUTPUT_USD;
  } else {
    usd = (inputTokens / 1000000) * OPENAI_PRICE_PER_M_INPUT_USD +
      (outputTokens / 1000000) * OPENAI_PRICE_PER_M_OUTPUT_USD;
  }
  return {
    inputTokens: inputTokens,
    outputTokens: outputTokens,
    usd: usd,
    inr: usd * USD_TO_INR,
    model: raw.model || '',
    free: free
  };
}

// Appends one row per bill read. Never blocks the reading if logging fails.
function logBillReadCost_(fileName, pages, cost, billNo, supplier) {
  try {
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    let sheet = ss.getSheetByName(COST_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(COST_SHEET_NAME);
      sheet.appendRow(COST_HEADERS);
      sheet.setFrozenRows(1);
    }
    let user = '';
    try {
      user = Session.getActiveUser().getEmail() || '';
    } catch (e) { /* not available for this deployment */ }
    sheet.appendRow([
      new Date(),
      user,
      cleanValue_(fileName),
      billNo,
      supplier,
      pages,
      cost.inputTokens,
      cost.outputTokens,
      Math.round(cost.usd * 1000000) / 1000000,
      Math.round(cost.inr * 10000) / 10000,
      cost.model || ''
    ]);
  } catch (e) {
    console.error('Cost log write failed: ' + e);
  }
}

// Data for the "AI Cost" tab: totals plus the latest rows (newest first).
function getCostLog() {
  const pricing = {
    provider: AI_PROVIDER,
    model: OPENAI_MODEL,
    inPerM: OPENAI_PRICE_PER_M_INPUT_USD,
    outPerM: OPENAI_PRICE_PER_M_OUTPUT_USD,
    geminiModel: GEMINI_MODEL,
    geminiFree: GEMINI_FREE_TIER,
    usdToInr: USD_TO_INR
  };
  const summary = {
    count: 0, usd: 0, inr: 0,
    todayCount: 0, todayUsd: 0, todayInr: 0,
    monthCount: 0, monthUsd: 0, monthInr: 0
  };
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(COST_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return { rows: [], total: 0, summary: summary, pricing: pricing };
  }

  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const todayKey = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const monthKey = Utilities.formatDate(now, tz, 'yyyy-MM');
  const values = sheet.getRange(2, 1, sheet.getLastRow() - 1, COST_HEADERS.length).getValues();

  const rows = [];
  for (let i = values.length - 1; i >= 0; i -= 1) {
    const r = values[i];
    if (!r[0] && !r[2]) {
      continue;
    }
    const isDate = Object.prototype.toString.call(r[0]) === '[object Date]';
    const when = isDate ? r[0] : null;
    const usd = Number(r[8]) || 0;
    const inr = Number(r[9]) || 0;

    summary.count += 1;
    summary.usd += usd;
    summary.inr += inr;
    if (when) {
      if (Utilities.formatDate(when, tz, 'yyyy-MM-dd') === todayKey) {
        summary.todayCount += 1;
        summary.todayUsd += usd;
        summary.todayInr += inr;
      }
      if (Utilities.formatDate(when, tz, 'yyyy-MM') === monthKey) {
        summary.monthCount += 1;
        summary.monthUsd += usd;
        summary.monthInr += inr;
      }
    }
    if (rows.length < 500) {
      rows.push({
        time: when ? Utilities.formatDate(when, tz, 'dd/MM/yyyy HH:mm') : cleanValue_(r[0]),
        user: cleanValue_(r[1]),
        file: cleanValue_(r[2]),
        bill: cleanValue_(r[3]),
        supplier: cleanValue_(r[4]),
        pages: Number(r[5]) || 0,
        inTok: Number(r[6]) || 0,
        outTok: Number(r[7]) || 0,
        usd: usd,
        inr: inr,
        model: cleanValue_(r[10])
      });
    }
  }
  return { rows: rows, total: summary.count, summary: summary, pricing: pricing };
}

function sanitizeBillRead_(parsed) {
  const out = {};
  ['po_no', 'bill_no', 'supplier', 'legal_name', 'bill_date', 'item', 'amount', 'gst'].forEach((key) => {
    const item = parsed && parsed[key];
    const value = item && item.value !== null && item.value !== undefined ? cleanValue_(item.value) : '';
    const confidence = item ? Number(item.confidence) : 0;
    out[key] = {
      value: value || null,
      confidence: value && isFinite(confidence) ? Math.max(0, Math.min(1, confidence)) : 0
    };
  });
  const cands = parsed && Array.isArray(parsed.po_candidates) ? parsed.po_candidates : [];
  out.po_candidates = uniqueValues_(cands.map((c) => cleanValue_(c))).slice(0, 8);
  return out;
}
