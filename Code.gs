var SRM_STORAGE_KEY = 'srm-local-store:v1';
var SRM_SHEET_NAME = 'SRM Local Server Data';
var SRM_BACKUP_NAME = 'srm-data.json';
var SRM_TIME_ZONE = 'Asia/Kolkata';
var SRM_API = null;
var SRM_SPREADSHEET_CACHE = null;
var SRM_PENDING_STATE = null;
var SRM_HEADER_CACHE = {};
var SRM_FORMAT_CACHE = {};
var SRM_BACKUP_CACHE = {};
var SRM_FRESH_START_PROPERTY = 'SRM_FRESH_START_20261127';
var SRM_LAST_WARNING = '';
var SRM_GRN_SNAPSHOT = null;
var SRM_ROLLBACK_STATE = null;
var SRM_CACHE_TTL = 300;

function timed_(label, fn) {
  var start = typeof performance !== 'undefined' && performance && typeof performance.now === 'function'
    ? performance.now() : Date.now();
  try {
    return fn();
  } finally {
    var end = typeof performance !== 'undefined' && performance && typeof performance.now === 'function'
      ? performance.now() : Date.now();
    console.log(label + ': ' + (Math.round((end - start) * 10) / 10) + ' ms');
  }
}

function srmCacheKey_(name) {
  return SRM_STORAGE_KEY + ':ref:' + String(name);
}

function srmCacheGet_(name) {
  try {
    var raw = CacheService.getScriptCache().get(srmCacheKey_(name));
    return raw ? JSON.parse(raw) : null;
  } catch (error) {
    return null;
  }
}

function srmCacheSet_(name, value) {
  try {
    CacheService.getScriptCache().put(srmCacheKey_(name), JSON.stringify(value), SRM_CACHE_TTL);
  } catch (error) {
    return value;
  }
  return value;
}

function srmInvoiceRecordsCacheName_(po) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(po || '').trim().toLowerCase());
  var hash = bytes.map(function (byte) { return ('0' + (byte & 255).toString(16)).slice(-2); }).join('');
  var version = PropertiesService.getScriptProperties().getProperty('SRM_INVOICE_RECORD_CACHE_VERSION') || '0';
  return 'invoiceRecords:' + version + ':' + hash;
}

function srmInvalidateCache_() {
  try {
    var cache = CacheService.getScriptCache();
    ['vendors', 'products', 'openPoSummary'].forEach(function (name) { cache.remove(srmCacheKey_(name)); });
    var properties = PropertiesService.getScriptProperties();
    var version = Number(properties.getProperty('SRM_INVOICE_RECORD_CACHE_VERSION')) || 0;
    properties.setProperty('SRM_INVOICE_RECORD_CACHE_VERSION', String(Math.max(Date.now(), version + 1)));
    var financeVersion = Number(properties.getProperty('SRM_FINANCE_QUEUE_CACHE_VERSION')) || 0;
    properties.setProperty('SRM_FINANCE_QUEUE_CACHE_VERSION', String(Math.max(Date.now(), financeVersion + 1)));
  } catch (error) {
    return;
  }
}

  function srmCaptureGrn_(state) {
    if (SRM_GRN_SNAPSHOT === null && state && state.counters) {
      SRM_GRN_SNAPSHOT = { grn: Number(state.counters.grn), dcGrn: Number(state.counters.dcGrn), invoiceGrn: Number(state.counters.invoiceGrn) };
    }
  }

function srmFormulaSafe_(value) {
  var raw = String(value === null || value === undefined ? '' : value);
  if (/^'[=+\-@]/.test(raw)) return raw;
  return /^[=+\-@]/.test(raw) ? "'" + raw : raw;
}

function srmUnescapeCell_(value) {
  var raw = String(value === null || value === undefined ? '' : value);
  return /^'[=+\-@]/.test(raw) ? raw.slice(1) : raw;
}

function srmEmptyState_() {
  return {
    version: 1,
    pos: [],
    arrivals: [],
    mismatches: [],
    materialEntries: [],
    invoiceTransactions: [],
    financeSubmissions: [],
    counters: { poLine: 0, grn: 4999, material: 0, dcTracking: 0, invTracking: 0, invoiceDc: 0 }
  };
}

function srmEnsureFreshStart_(spreadsheet) {
  var properties = PropertiesService.getScriptProperties();
  if (properties.getProperty(SRM_FRESH_START_PROPERTY) === '1') return;
  var ss = spreadsheet || srmGetSpreadsheet_();
  var current = null;
  try {
    current = srmReadTabularState_(ss, srmReadKeyValue_(ss.getSheetByName('Meta')));
  } catch (error) {
    current = null;
  }
  if (!srmStateHasRows_(current)) srmWriteState_(ss, srmEmptyState_());
  properties.setProperty(SRM_FRESH_START_PROPERTY, '1');
}

function srmNowStamp_() {
  return Utilities.formatDate(new Date(), SRM_TIME_ZONE, 'yyyy-MM-dd HH:mm:ss');
}

function srmGetSpreadsheet_() {
  if (SRM_SPREADSHEET_CACHE) {
    console.log('open spreadsheet: 0 ms');
    return SRM_SPREADSHEET_CACHE;
  }
  var activeSpreadsheet = timed_('open spreadsheet', function () {
    return typeof SpreadsheetApp.getActiveSpreadsheet === 'function'
      ? SpreadsheetApp.getActiveSpreadsheet()
      : null;
  });
  if (activeSpreadsheet && typeof activeSpreadsheet.getId === 'function') {
    SRM_SPREADSHEET_CACHE = activeSpreadsheet;
    return activeSpreadsheet;
  }
  var properties = PropertiesService.getScriptProperties();
  var spreadsheetId = properties.getProperty('SRM_SPREADSHEET_ID');
  if (!spreadsheetId) throw new Error('No bound spreadsheet is active and SRM_SPREADSHEET_ID is not configured.');
  var spreadsheet = timed_('open spreadsheet', function () { return SpreadsheetApp.openById(spreadsheetId); });
  if (!spreadsheet || typeof spreadsheet.getId !== 'function') throw new Error('Configured SRM spreadsheet could not be opened.');
  SRM_SPREADSHEET_CACHE = spreadsheet;
  return spreadsheet;
}

function srmSpreadsheetUrl_(spreadsheet) {
  var target = spreadsheet || srmGetSpreadsheet_();
  return target && typeof target.getUrl === 'function' ? String(target.getUrl() || '') : '';
}

function srmFlushSpreadsheet_() {
  if (typeof SpreadsheetApp !== 'undefined' && typeof SpreadsheetApp.flush === 'function') SpreadsheetApp.flush();
}

function srmIsValidState_(value) {
  return !!(value && typeof value === 'object' && !Array.isArray(value) && Array.isArray(value.pos) &&
    Array.isArray(value.arrivals) && Array.isArray(value.mismatches) && Array.isArray(value.materialEntries) &&
    Array.isArray(value.invoiceTransactions) && Array.isArray(value.financeSubmissions) &&
    value.counters && typeof value.counters === 'object' && !Array.isArray(value.counters));
}

function srmStateHasRows_(state) {
  if (!srmIsValidState_(state)) return false;
  return ['pos', 'arrivals', 'mismatches', 'materialEntries', 'invoiceTransactions', 'financeSubmissions']
    .some(function (key) { return state[key].length > 0; });
}

function srmStateNeedsHydration_(state, backupState) {
  if (!srmIsValidState_(state) || !srmIsValidState_(backupState)) return false;
  var keys = ['pos', 'arrivals', 'mismatches', 'materialEntries', 'invoiceTransactions', 'financeSubmissions'];
  var idFields = { pos: 'po', arrivals: 'id', mismatches: 'id', materialEntries: 'entryId', invoiceTransactions: 'transactionId', financeSubmissions: 'id' };
  return keys.some(function (key) {
    var actual = state[key];
    var expected = backupState[key];
    if (actual.length !== expected.length) return true;
    var field = idFields[key];
    for (var i = 0; i < expected.length; i++) {
      var expectedId = String(expected[i] && expected[i][field] === undefined ? i : expected[i][field]);
      var actualId = String(actual[i] && actual[i][field] === undefined ? i : actual[i][field]);
      if (expectedId !== actualId) return true;
    }
    return false;
  });
}

function srmCol_(header, field, type) {
  return [header, field, type];
}

var SRM_TABLE_DEFS = {
  'PO_Lines': [
    srmCol_('PO No', 'po', 'text'),
    srmCol_('PO Date', 'poDate', 'date'),
    srmCol_('Supplier', 'vendor', 'text'),
    srmCol_('Department', 'dept', 'text'),
    srmCol_('Line ID', 'lineId', 'text'),
    srmCol_('Product Name', 'product', 'text'),
    srmCol_('Unit', 'packSize', 'text'),
    srmCol_('PO Qty', 'poQty', 'number'),
    srmCol_('Rate', 'poRate', 'number'),
    srmCol_('GST %', 'poGst', 'number'),
    srmCol_('Line Total', 'poTotal', 'number'),
    srmCol_('DC Received Qty', 'recQty', 'number'),
    srmCol_('Material Qty', 'materialQty', 'number'),
    srmCol_('Invoice Qty', 'invQty', 'number'),
    srmCol_('Invoice Balance', 'invoiceBalance', 'number'),
    srmCol_('Material Status', 'poMaterialStatus', 'text'),
    srmCol_('Invoice Status', 'invoiceStatus', 'text'),
    srmCol_('PO Status', 'poStatus', 'text'),
    srmCol_('Mismatch', 'mismatchStatus', 'text'),
    srmCol_('Sl No', 'sl', 'number'),
    srmCol_('Category', 'category', 'text'),
    srmCol_('Invoice No', 'invNo', 'text'),
    srmCol_('Invoice Date', 'invDate', 'date'),
    srmCol_('Invoice Value', 'invValue', 'number'),
    srmCol_('PO Value', 'poValue', 'number'),
    srmCol_('Pending PO Value', 'pendPoValue', 'number'),
    srmCol_('Discount Savings', 'discountSavings', 'number'),
    srmCol_('DC Date', 'dcDate', 'date'),
    srmCol_('Receipt Status', 'recStatus', 'text'),
    srmCol_('Line No', 'lineNo', 'number'),
    srmCol_('PO Amount', 'poAmount', 'number'),
    srmCol_('GST Amount', 'poGstAmount', 'number'),
    srmCol_('DC No', 'dcNo', 'text'),
    srmCol_('PO Total', 'poTotal', 'number'),
    srmCol_('Invoice Rate', 'invRate', 'number'),
    srmCol_('Invoice GST', 'invGst', 'number'),
    srmCol_('Invoice Amount', 'invAmount', 'number'),
    srmCol_('Invoice GST Amount', 'invGstAmount', 'number'),
    srmCol_('Invoice Total', 'invTotal', 'number'),
    srmCol_('Excess Qty', 'excessQty', 'number'),
    srmCol_('Invoice Qty Diff', 'invQtyDiff', 'number'),
    srmCol_('Invoice Rate Diff', 'invRateDiff', 'number'),
    srmCol_('Invoice Amount Diff', 'invAmountDiff', 'number'),
    srmCol_('Invoice GST Diff', 'invGstDiff', 'number'),
    srmCol_('Mismatch Types', 'mismatchTypes', 'text'),
    srmCol_('Mismatch Count', 'mismatchCount', 'number'),
    srmCol_('Open Mismatch Count', 'openMismatchCount', 'number'),
    srmCol_('Opening Received Qty', 'openingRecQty', 'number'),
    srmCol_('Receipt Count', 'receiptCount', 'number'),
    srmCol_('Last Receipt On', 'lastReceiptOn', 'datetime'),
    srmCol_('Invoice Round Off', 'invRoundOff', 'number'),
    srmCol_('Invoice Discount', 'invDiscount', 'number'),
    srmCol_('Invoice Taxable Pre-GST', 'invNetAmount', 'number'),
    srmCol_('Invoice Grand Total', 'invGrandTotal', 'number'),
    srmCol_('Invoice Entry Saved', 'invEntrySaved', 'text'),
    srmCol_('Invoice DC No', 'invDcNo', 'text'),
    srmCol_('Invoice DC Qty', 'invDcQty', 'number'),
    srmCol_('Invoice Net Qty', 'invNetQty', 'number'),
    srmCol_('Invoice DC Included', 'invDcIncluded', 'text'),
    srmCol_('Accounted Qty', 'acctQty', 'number'),
    srmCol_('Pending Accounted Qty', 'pendAcctQty', 'number'),
    srmCol_('Pending Qty', 'pendQty', 'number'),
    srmCol_('Invoice Reconciliation Status', 'invReconStatus', 'text'),
    srmCol_('Closed On', 'closedOn', 'text'),
    srmCol_('Invoice Tax Type', 'invTaxType', 'text'),
    srmCol_('Invoice Attachment Ref', 'invAttachmentRef', 'text'),
    srmCol_('Invoice Remarks', 'invRemarks', 'text'),
    srmCol_('PO Round Off', 'poRoundOff', 'number'),
    srmCol_('PO Discount', 'poDiscount', 'number'),
    srmCol_('GST Price Mode', 'poGstMode', 'text'),
    srmCol_('PO Tax Type', 'poTaxType', 'text'),
    srmCol_('PO Automatic GST Amount', 'poAutoGstAmount', 'number'),
    srmCol_('PO CGST', 'poCgst', 'number'),
    srmCol_('PO SGST', 'poSgst', 'number'),
    srmCol_('PO IGST', 'poIgst', 'number'),
    srmCol_('PO GST Manual Override', 'poGstManual', 'boolean'),
    srmCol_('PO GST Override Reason', 'poGstOverrideReason', 'text'),
    srmCol_('PO Grand Total', 'poGrandTotal', 'number'),
    srmCol_('PO Discount Timing', 'poDiscountTiming', 'text'),
    srmCol_('PO Discount Type', 'poDiscountType', 'text'),
    srmCol_('PO Discount Percent', 'poDiscountPercent', 'number'),
    srmCol_('PO Line Discount', 'poLineDiscount', 'number'),
    srmCol_('PO Taxable Amount', 'poTaxableAmount', 'number'),
    srmCol_('PO Summary Amount', 'poSummaryAmount', 'number'),
    srmCol_('PO Summary Taxable Amount', 'poSummaryTaxableAmount', 'number'),
    srmCol_('PO Summary GST Amount', 'poSummaryGstAmount', 'number'),
    srmCol_('PO Summary CGST', 'poSummaryCgst', 'number'),
    srmCol_('PO Summary SGST', 'poSummarySgst', 'number'),
    srmCol_('PO Summary IGST', 'poSummaryIgst', 'number'),
    srmCol_('PO Summary GST Mode', 'poSummaryGstMode', 'text'),
    srmCol_('PO Summary Total', 'poSummaryTotal', 'number')
  ],
  'Arrivals': [
    srmCol_('Arrival ID', 'id', 'text'),
    srmCol_('Type', 'receiptSource', 'text'),
    srmCol_('DC / Ref No', 'dcNo', 'text'),
    srmCol_('Date', 'dcDate', 'date'),
    srmCol_('PO No', 'linkedPo', 'text'),
    srmCol_('GRN No', 'grnNo', 'text'),
    srmCol_('Round Off', 'roundOff', 'number'),
    srmCol_('DC Total', 'dcTotal', 'number'),
    srmCol_('Grand Total', 'grandTotal', 'number'),
    srmCol_('Product Name', 'product', 'text'),
    srmCol_('Qty', 'recQty', 'number'),
    srmCol_('DC Status', 'invoiceStatus', 'text'),
    srmCol_('Linked Invoice No', 'invoicedInvNo', 'text'),
    srmCol_('Department', 'dept', 'text'),
    srmCol_('Category', 'category', 'text'),
    srmCol_('Supplier', 'vendor', 'text'),
    srmCol_('Linked On', 'linkedOn', 'datetime'),
    srmCol_('Created On', 'createdOn', 'datetime'),
    srmCol_('Linked Line ID', 'linkedLineId', 'text'),
    srmCol_('Link Mode', 'linkMode', 'text'),
    srmCol_('Pack Size', 'packSize', 'text'),
    srmCol_('Receipt Status', 'receiptStatus', 'text'),
    srmCol_('Applied On', 'appliedOn', 'datetime'),
    srmCol_('Lot No', 'lotNo', 'text'),
    srmCol_('Expiry Date', 'expiryDate', 'date'),
    srmCol_('Stock Verified', 'stockVerified', 'text'),
    srmCol_('Verified On', 'verifiedOn', 'datetime'),
    srmCol_('DC Remarks', 'dcRemarks', 'text'),
    srmCol_('Product Remarks', 'productRemarks', 'text'),
    srmCol_('Invoiced Qty', 'invoicedQty', 'number'),
    srmCol_('Invoice ID', 'invoiceId', 'text'),
    srmCol_('Invoiced On', 'invoicedOn', 'datetime'),
    srmCol_('Closed On', 'closedOn', 'datetime'),
    srmCol_('Linked DC Nos', 'linkedDcNos', 'list')
  ],
  'Invoice_Transactions': [
    srmCol_('Invoice No', 'invNo', 'text'),
    srmCol_('Invoice Date', 'invDate', 'date'),
    srmCol_('PO No', 'po', 'text'),
    srmCol_('Linked DC No', 'referenceDcNo', 'text'),
    srmCol_('GRN No', 'grnNo', 'text'),
    srmCol_('DC GRN No', 'grn', 'text'),
    srmCol_('DC No', 'dcNo', 'text'),
    srmCol_('Product Name', 'product', 'text'),
    srmCol_('Invoice Qty', 'invQty', 'number'),
    srmCol_('Rate', 'invRate', 'number'),
    srmCol_('GST %', 'invGst', 'number'),
    srmCol_('Base Amount', 'invAmount', 'number'),
    srmCol_('Discount (₹)', 'invDiscount', 'number'),
    srmCol_('Taxable Pre-GST', 'invNetAmount', 'number'),
    srmCol_('GST Amount', 'invGstAmount', 'number'),
    srmCol_('Total Amount', 'invTotal', 'number'),
    srmCol_('Transaction ID', 'transactionId', 'text'),
    srmCol_('Invoice ID', 'invoiceId', 'text'),
    srmCol_('PO Date', 'poDate', 'date'),
    srmCol_('Department', 'dept', 'text'),
    srmCol_('Supplier', 'vendor', 'text'),
    srmCol_('Line ID', 'lineId', 'text'),
    srmCol_('Line No', 'lineNo', 'number'),
    srmCol_('Category', 'category', 'text'),
    srmCol_('Unit', 'packSize', 'text'),
    srmCol_('PO Qty', 'poQty', 'number'),
    srmCol_('PO Rate', 'poRate', 'number'),
    srmCol_('PO GST %', 'poGst', 'number'),
    srmCol_('PO Total', 'poTotal', 'number'),
    srmCol_('Invoice Round Off', 'invRoundOff', 'number'),
    srmCol_('Tax Type', 'taxType', 'text'),
    srmCol_('Attachment Ref', 'attachmentRef', 'text'),
    srmCol_('Remarks', 'remarks', 'text'),
    srmCol_('Created On', 'createdOn', 'datetime'),
    srmCol_('Linked DC Nos', 'linkedDcNos', 'list'),
    srmCol_('GST Price Mode', 'gstMode', 'text')
  ],
  'Mismatches': [
    srmCol_('Mismatch ID', 'id', 'text'),
    srmCol_('Key', 'key', 'text'),
    srmCol_('Line ID', 'lineId', 'text'),
    srmCol_('PO No', 'po', 'text'),
    srmCol_('Product Name', 'product', 'text'),
    srmCol_('Type', 'type', 'text'),
    srmCol_('PO Value', 'poValue', 'number'),
    srmCol_('Actual Value', 'actualValue', 'number'),
    srmCol_('Difference', 'difference', 'number'),
    srmCol_('Unit', 'unit', 'text'),
    srmCol_('Remarks', 'remarks', 'text'),
    srmCol_('Resolution', 'resolution', 'text'),
    srmCol_('Active', 'active', 'boolean'),
    srmCol_('Detected On', 'detectedOn', 'datetime'),
    srmCol_('Updated On', 'updatedOn', 'datetime'),
    srmCol_('Resolved On', 'resolvedOn', 'datetime')
  ],
  'Material_Entries': [
    srmCol_('Entry ID', 'entryId', 'text'),
    srmCol_('Confirmation Type', 'confirmationType', 'text'),
    srmCol_('Supplier', 'vendor', 'text'),
    srmCol_('Product Name', 'product', 'text'),
    srmCol_('Qty', 'recQty', 'number'),
    srmCol_('PO No', 'po', 'text'),
    srmCol_('Line ID', 'lineId', 'text'),
    srmCol_('DC No', 'dcNo', 'text'),
    srmCol_('DC Date', 'dcDate', 'date'),
    srmCol_('Invoice No', 'invNo', 'text'),
    srmCol_('Invoice Date', 'invDate', 'date'),
    srmCol_('Rate', 'invRate', 'number'),
    srmCol_('GST %', 'invGst', 'number'),
    srmCol_('Base Amount', 'invAmount', 'number'),
    srmCol_('Discount (₹)', 'discount', 'number'),
    srmCol_('Taxable Pre-GST', 'invNetAmount', 'number'),
    srmCol_('GST Amount', 'invGstAmount', 'number'),
    srmCol_('Total Amount', 'invTotal', 'number'),
    srmCol_('Invoice Grand Total', 'invGrandTotal', 'number'),
    srmCol_('Status', 'status', 'text'),
    srmCol_('Processed On', 'processedOn', 'datetime'),
    srmCol_('Processed DC No', 'processedDcNo', 'text'),
    srmCol_('Applied Invoice ID', 'appliedInvoiceId', 'text'),
    srmCol_('Created On', 'createdOn', 'datetime'),
    srmCol_('Updated On', 'updatedOn', 'datetime'),
    srmCol_('Tax Type', 'taxType', 'text'),
    srmCol_('Round Off', 'roundOff', 'number'),
    // Keep the legacy sheet column so its existing values are preserved.
    srmCol_('Tracking ID', 'trackingId', 'text'),
    srmCol_('GRN No', 'grnNo', 'text'),
    srmCol_('GST Price Mode', 'gstMode', 'text'),
    srmCol_('Pack Size', 'packSize', 'text')
  ],
  'Finance_Submissions': [
    srmCol_('Invoice ID', 'invoiceId', 'text'),
    srmCol_('PO No', 'po', 'text'),
    srmCol_('Invoice No', 'invNo', 'text'),
    srmCol_('Sent Status', 'sentStatus', 'text'),
    srmCol_('Sent Date', 'sentDate', 'date'),
    srmCol_('Updated On', 'updatedOn', 'datetime'),
    srmCol_('GRN No', 'grnNo', 'text'),
    srmCol_('Sent At', 'sentAt', 'datetime')
  ]
};

var SRM_LEGACY_COLLECTIONS = {
  'PO_Lines': 'pos',
  'Arrivals': 'arrivals',
  'Mismatches': 'mismatches',
  'Material_Entries': 'materialEntries',
  'Invoice_Transactions': 'invoiceTransactions',
  'Finance_Submissions': 'financeSubmissions'
};

var SRM_COUNTER_KEYS = {
  'PO_LINE_COUNTER': ['poLine', 0],
  'GRN_COUNTER': ['grn', 4999],
  'DC_GRN_COUNTER': ['dcGrn', 4999],
  'INVOICE_GRN_COUNTER': ['invoiceGrn', 4999],
  'MATERIAL_COUNTER': ['material', 0],
  'DC_TRACKING_COUNTER': ['dcTracking', 0],
  'INVOICE_TRACKING_COUNTER': ['invTracking', 0],
  'INVOICE_DC_COUNTER': ['invoiceDc', 0]
};

function srmEnsureHeader_(spreadsheet, name, headers) {
  var label = String(name || '');
  if (!spreadsheet || typeof spreadsheet.getSheetByName !== 'function' || typeof spreadsheet.insertSheet !== 'function') {
    throw new Error('Spreadsheet is unavailable for worksheet ' + (label || '(unnamed)') + '.');
  }
  var sheet = spreadsheet.getSheetByName(label) || spreadsheet.insertSheet(label);
  if (!sheet || typeof sheet.getLastRow !== 'function') {
    throw new Error('Worksheet ' + label + ' could not be resolved.');
  }
  var list = Array.isArray(headers) ? headers : [];
  if (!list.length) return sheet;
  var cacheKey = String(spreadsheet.getId ? spreadsheet.getId() : 'sheet') + ':' + label + ':' + list.join('|');
  if (SRM_HEADER_CACHE[cacheKey]) return sheet;
  var lastRow = Number(sheet.getLastRow()) || 0;
  var lastColumn = typeof sheet.getLastColumn === 'function' ? Number(sheet.getLastColumn()) || 0 : list.length;
  var current = [];
  if (lastRow > 0 && lastColumn >= list.length) current = sheet.getRange(1, 1, 1, list.length).getValues()[0].map(String);
  var matches = current.length === list.length && lastColumn >= list.length && list.every(function (header, index) { return current[index] === header; });
  if (matches) {
    SRM_HEADER_CACHE[cacheKey] = true;
    return sheet;
  }
  var previous = [];
  if (lastRow > 0 && lastColumn > 0) previous = sheet.getRange(1, 1, lastRow, lastColumn).getValues();
  var oldHeaders = previous.length ? previous[0].map(String) : [];
  var values = [list.slice()];
  for (var row = 1; row < previous.length; row++) {
    values.push(list.map(function (header) {
      var index = oldHeaders.indexOf(header);
      return index >= 0 ? previous[row][index] : '';
    }));
  }
  sheet.clearContents();
  sheet.getRange(1, 1, values.length, list.length).setValues(values);
  SRM_HEADER_CACHE[cacheKey] = true;
  return sheet;
}

function srmEnsureTabularSheets_(spreadsheet) {
  Object.keys(SRM_TABLE_DEFS).forEach(function (name) {
    var headers = SRM_TABLE_DEFS[name].map(function (column) { return column[0]; });
    srmEnsureHeader_(spreadsheet, name, headers);
  });
  ['Counters', 'Meta'].forEach(function (name) {
    srmEnsureHeader_(spreadsheet, name, ['Key', 'Value']);
  });
  srmEnsureHeader_(spreadsheet, 'PO_GST_Audit', [
    'Timestamp', 'Actor', 'PO No', 'Action', 'Automatic GST Amount', 'Previous GST Amount',
    'New GST Amount', 'Tax Type', 'CGST', 'SGST', 'IGST', 'Discount', 'Round Off',
    'Total Amount', 'Reason'
  ]);
}

function srmDateText_(value, includeTime) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return Utilities.formatDate(value, SRM_TIME_ZONE, includeTime ? 'dd-MM-yyyy HH:mm:ss' : 'dd-MM-yyyy');
  }
  var raw = String(value === null || value === undefined ? '' : value).trim();
  if (!raw) return '';
  var date = raw.slice(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return raw;
  var pieces = date.split('-');
  var result = pieces[2] + '-' + pieces[1] + '-' + pieces[0];
  if (includeTime) {
    var time = raw.length >= 23 && /^\d{2}:\d{2}:\d{2}\.\d{3}$/.test(raw.slice(11, 23))
      ? raw.slice(11, 23)
      : (raw.length >= 19 ? raw.slice(11, 19) : '00:00:00');
    result += ' ' + time;
  }
  return result;
}

function srmParseDateText_(value, includeTime) {
  var raw = String(value === null || value === undefined ? '' : value).trim();
  if (!raw) return '';
  if (/^\d{4}-\d{2}-\d{2}/.test(raw)) {
    if (!includeTime) return raw.slice(0, 10);
    if (raw.length >= 23 && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\.\d{3}/.test(raw)) return raw.slice(0, 23);
    return raw.length >= 19 ? raw.slice(0, 19) : raw.slice(0, 10);
  }
  var match = raw.match(/^(\d{2})-(\d{2})-(\d{4})(?:[ T](\d{2}):(\d{2})(?::(\d{2})(?:\.(\d{3}))?)?)?$/);
  if (!match) return raw;
  var result = match[3] + '-' + match[2] + '-' + match[1];
  if (includeTime) {
    result += ' ' + (match[4] || '00') + ':' + (match[5] || '00') + ':' + (match[6] || '00');
    if (match[7]) result += '.' + match[7];
  }
  return result;
}

function srmFormatCell_(value, type) {
  if (type === 'number') {
    if (value === '' || value === null || value === undefined) return '';
    var number = Number(value);
    return Number.isFinite(number) ? number : 0;
  }
  if (type === 'date') return srmDateText_(value, false);
  if (type === 'datetime') return srmDateText_(value, true);
  if (type === 'boolean') return value === true || String(value).toUpperCase() === 'TRUE' ? 'TRUE' : 'FALSE';
  if (type === 'list') return srmFormulaSafe_(Array.isArray(value) ? value.join(', ') : String(value === null || value === undefined ? '' : value));
  return srmFormulaSafe_(value === null || value === undefined ? '' : String(value));
}

function srmParseCell_(value, type) {
  if (type === 'number') {
    if (value === '' || value === null || value === undefined) return '';
    var number = Number(value);
    return Number.isFinite(number) ? number : 0;
  }
  if (type === 'date') return srmParseDateText_(value, false);
  if (type === 'datetime') return srmParseDateText_(value, true);
  if (type === 'boolean') return value === true || String(value).toUpperCase() === 'TRUE';
  if (type === 'list') {
    var raw = srmUnescapeCell_(String(value === null || value === undefined ? '' : value).trim());
    return raw ? raw.split(',').map(function (item) { return srmUnescapeCell_(item.trim()); }).filter(Boolean) : [];
  }
  return srmUnescapeCell_(value === null || value === undefined ? '' : String(value));
}

function srmWriteTable_(spreadsheet, name, rows) {
  var definitions = SRM_TABLE_DEFS[name];
  if (!definitions) throw new Error('Unknown worksheet ' + name + '.');
  var headers = definitions.map(function (column) { return column[0]; });
  var sheet = srmEnsureHeader_(spreadsheet, name, headers);
  var values = rows && rows.length ? rows.map(function (row) {
    return definitions.map(function (column) { return srmFormatCell_(row[column[1]], column[2]); });
  }) : [];
  var all = [headers].concat(values);
  sheet.clearContents();
  var formatKey = String(spreadsheet.getId ? spreadsheet.getId() : 'sheet') + ':' + name;
  if (!SRM_FORMAT_CACHE[formatKey]) {
    definitions.forEach(function (column, index) {
      if (column[2] !== 'date' && column[2] !== 'datetime') return;
      sheet.getRange(1, index + 1, Math.max(2, all.length), 1).setNumberFormat('@');
    });
    SRM_FORMAT_CACHE[formatKey] = true;
  }
  sheet.getRange(1, 1, all.length, headers.length).setValues(all);
}

function srmReadTable_(spreadsheet, name) {
  if (!spreadsheet || typeof spreadsheet.getSheetByName !== 'function') throw new Error('Spreadsheet is unavailable for worksheet ' + name + '.');
  var definitions = SRM_TABLE_DEFS[name];
  if (!definitions) throw new Error('Unknown worksheet ' + name + '.');
  var sheet = spreadsheet.getSheetByName(name);
  var headers = definitions.map(function (column) { return column[0]; });
  if (!sheet || typeof sheet.getLastRow !== 'function' || Number(sheet.getLastRow()) < 2) return [];
  var values = sheet.getRange(2, 1, Number(sheet.getLastRow()) - 1, headers.length).getValues();
  var rows = [];
  values.forEach(function (row) {
    if (row.every(function (value) { return value === '' || value === null || value === undefined; })) return;
    var record = {};
    definitions.forEach(function (column, index) { record[column[1]] = srmParseCell_(row[index], column[2]); });
    rows.push(record);
  });
  return rows;
}

function srmReadKeyValue_(sheet) {
  var result = {};
  if (!sheet || typeof sheet.getLastRow !== 'function' || typeof sheet.getRange !== 'function' || Number(sheet.getLastRow()) < 2) return result;
  var values = sheet.getRange(2, 1, Number(sheet.getLastRow()) - 1, 2).getValues();
  values.forEach(function (row) {
    if (row[0] !== '') result[String(row[0])] = String(row[1]);
  });
  return result;
}

function srmWriteKeyValue_(spreadsheet, name, object) {
  var headers = ['Key', 'Value'];
  var sheet = srmEnsureHeader_(spreadsheet, name, headers);
  sheet.clearContents();
  var keys = Object.keys(object || {}).sort();
  var values = keys.map(function (key) {
    var value = object[key];
    return [srmFormulaSafe_(String(key)), srmFormulaSafe_(value === null || value === undefined ? '' : String(value))];
  });
  var all = [headers].concat(values);
  sheet.getRange(1, 1, Math.max(2, all.length), 2).setNumberFormat('@');
  sheet.getRange(1, 1, all.length, 2).setValues(all);
}

function srmAppendPoGstAudit_(entry) {
  var spreadsheet = srmGetSpreadsheet_();
  var headers = [
    'Timestamp', 'Actor', 'PO No', 'Action', 'Automatic GST Amount', 'Previous GST Amount',
    'New GST Amount', 'Tax Type', 'CGST', 'SGST', 'IGST', 'Discount', 'Round Off',
    'Total Amount', 'Reason'
  ];
  var sheet = srmEnsureHeader_(spreadsheet, 'PO_GST_Audit', headers);
  var values = [
    srmFormulaSafe_(entry.timestamp || srmNowStamp_()),
    srmFormulaSafe_(entry.actor || ''),
    srmFormulaSafe_(entry.po || ''),
    srmFormulaSafe_(entry.action || ''),
    Number(entry.automaticGstAmount) || 0,
    Number(entry.previousGstAmount) || 0,
    Number(entry.newGstAmount) || 0,
    srmFormulaSafe_(entry.taxType || ''),
    Number(entry.cgst) || 0,
    Number(entry.sgst) || 0,
    Number(entry.igst) || 0,
    Number(entry.discount) || 0,
    Number(entry.roundOff) || 0,
    Number(entry.totalAmount) || 0,
    srmFormulaSafe_(entry.reason || '')
  ];
  sheet.getRange(sheet.getLastRow() + 1, 1, 1, values.length).setValues([values]);
}

function readSheet_(spreadsheet, name) {
  return timed_('read ' + name, function () { return srmReadTable_(spreadsheet, name); });
}

function writeSheet_(spreadsheet, name, rows) {
  return timed_('write ' + name, function () { srmWriteTable_(spreadsheet, name, rows); });
}

function srmCounterValue_(counters, key) {
  var settings = SRM_COUNTER_KEYS[key];
  if (!settings) return 0;
  var source = counters || {};
  if (Object.prototype.hasOwnProperty.call(source, key) && source[key] !== '' && source[key] !== null && source[key] !== undefined) {
    var value = Number(source[key]);
    return Number.isFinite(value) ? value : settings[1];
  }
  if (Object.prototype.hasOwnProperty.call(source, settings[0]) && source[settings[0]] !== '' && source[settings[0]] !== null && source[settings[0]] !== undefined) {
    var legacy = Number(source[settings[0]]);
    return Number.isFinite(legacy) ? legacy : settings[1];
  }
  return settings[1];
}

function srmReadCounters_(spreadsheet) {
  if (!spreadsheet || typeof spreadsheet.getSheetByName !== 'function') return {};
  var counters = srmReadKeyValue_(spreadsheet.getSheetByName('Counters'));
  var result = {};
  Object.keys(SRM_COUNTER_KEYS).forEach(function (key) {
    var settings = SRM_COUNTER_KEYS[key];
    result[settings[0]] = srmCounterValue_(counters, key);
  });
  return result;
}

function srmReadLegacyCollection_(sheet) {
  if (!sheet || typeof sheet.getLastRow !== 'function' || typeof sheet.getRange !== 'function') return null;
  var lastRow = Number(sheet.getLastRow()) || 0;
  if (lastRow < 2) return null;
  var firstRow = sheet.getRange(1, 1, 1, 2).getValues()[0].map(String);
  if (firstRow[0].toLowerCase() !== 'id' || firstRow[1].toLowerCase() !== 'json') return null;
  var values = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  var rows = [];
  values.forEach(function (row) {
    if (!row[1]) return;
    try {
      var parsed = JSON.parse(row[1]);
      if (parsed && typeof parsed === 'object') rows.push(parsed);
    } catch (error) {
      return;
    }
  });
  return rows;
}

function srmMetaIsValid_(meta) {
  return !!(meta && String(meta.STORAGE_KEY || '') === SRM_STORAGE_KEY && (String(meta.INITIALIZED || '') === '1' || !!meta.UPDATED_AT || !!meta.BACKUP_FILE_ID));
}

function srmRowIdentity_(row, fields) {
  for (var i = 0; i < fields.length; i++) {
    var value = String(row && row[fields[i]] ? row[fields[i]] : '').trim();
    if (value) return value;
  }
  return '';
}

function srmMergeById_(base, incoming, fields) {
  var result = Array.isArray(base) ? base.slice() : [];
  var seen = {};
  result.forEach(function (row) {
    var id = srmRowIdentity_(row, fields);
    if (id) seen[id] = true;
  });
  (Array.isArray(incoming) ? incoming : []).forEach(function (row) {
    var id = srmRowIdentity_(row, fields);
    if (id && seen[id]) return;
    if (id) seen[id] = true;
    result.push(row);
  });
  return result;
}

function srmTabularHeadersValid_(spreadsheet) {
  if (!spreadsheet || typeof spreadsheet.getSheetByName !== 'function') return false;
  var names = Object.keys(SRM_TABLE_DEFS);
  names.push('Counters', 'Meta');
  return names.every(function (name) {
    var headers = SRM_TABLE_DEFS[name]
      ? SRM_TABLE_DEFS[name].map(function (column) { return column[0]; })
      : ['Key', 'Value'];
    var sheet = spreadsheet.getSheetByName(name);
    if (!sheet || typeof sheet.getLastColumn !== 'function' || Number(sheet.getLastColumn()) !== headers.length) return false;
    if (Number(sheet.getLastRow()) < 1) return false;
    var current = sheet.getRange(1, 1, 1, headers.length).getValues()[0].map(String);
    return headers.every(function (header, index) { return current[index] === header; });
  });
}

function srmReadTabularState_(spreadsheet, meta) {
  var ss = spreadsheet || srmGetSpreadsheet_();
  if (!ss || typeof ss.getSheetByName !== 'function') return null;
  var metadata = meta || srmReadKeyValue_(ss.getSheetByName('Meta'));
  if (!srmMetaIsValid_(metadata)) return null;
  return {
    version: Number(metadata.VERSION) || 1,
    pos: readSheet_(ss, 'PO_Lines'),
    arrivals: readSheet_(ss, 'Arrivals'),
    mismatches: readSheet_(ss, 'Mismatches'),
    materialEntries: readSheet_(ss, 'Material_Entries'),
    invoiceTransactions: readSheet_(ss, 'Invoice_Transactions'),
    financeSubmissions: readSheet_(ss, 'Finance_Submissions'),
    counters: timed_('read Counters', function () { return srmReadCounters_(ss); })
  };
}

function srmMaybeMigrateLegacy_(spreadsheet, meta) {
  if (!spreadsheet || typeof spreadsheet.getSheetByName !== 'function') return null;
  if (srmMetaIsValid_(meta || srmReadKeyValue_(spreadsheet.getSheetByName('Meta')))) return null;
  var legacy = null;
  var hasLegacy = false;
  Object.keys(SRM_LEGACY_COLLECTIONS).forEach(function (name) {
    var rows = srmReadLegacyCollection_(spreadsheet.getSheetByName(name));
    if (rows === null) return;
    hasLegacy = true;
    if (!legacy) legacy = { version: 1, pos: [], arrivals: [], mismatches: [], materialEntries: [], invoiceTransactions: [], financeSubmissions: [], counters: {} };
    legacy[SRM_LEGACY_COLLECTIONS[name]] = rows;
  });
  if (!hasLegacy || !legacy) return null;
  var current = srmReadTabularState_(spreadsheet, meta) || {
    version: 1, pos: [], arrivals: [], mismatches: [], materialEntries: [],
    invoiceTransactions: [], financeSubmissions: [], counters: {}
  };
  return {
    version: Number(legacy.version || current.version) || 1,
    pos: srmMergeById_(current.pos, legacy.pos, ['lineId', 'id']),
    arrivals: srmMergeById_(current.arrivals, legacy.arrivals, ['id']),
    mismatches: srmMergeById_(current.mismatches, legacy.mismatches, ['id']),
    materialEntries: srmMergeById_(current.materialEntries, legacy.materialEntries, ['entryId']),
    invoiceTransactions: srmMergeById_(current.invoiceTransactions, legacy.invoiceTransactions, ['transactionId', 'invoiceId']),
    financeSubmissions: srmMergeById_(current.financeSubmissions, legacy.financeSubmissions, ['invoiceId']),
    counters: current.counters || legacy.counters || {}
  };
}

function srmBackupFolder_(spreadsheet) {
  var cacheKey = String(spreadsheet && typeof spreadsheet.getId === 'function' ? spreadsheet.getId() : 'sheet');
  if (SRM_BACKUP_CACHE[cacheKey] && SRM_BACKUP_CACHE[cacheKey].folder) return SRM_BACKUP_CACHE[cacheKey].folder;
  var parents = null;
  try {
    parents = spreadsheet && typeof spreadsheet.getId === 'function' ? DriveApp.getFileById(spreadsheet.getId()).getParents() : null;
  } catch (error) {
    parents = null;
  }
  var folder = parents && typeof parents.hasNext === 'function' && parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  SRM_BACKUP_CACHE[cacheKey] = SRM_BACKUP_CACHE[cacheKey] || {};
  SRM_BACKUP_CACHE[cacheKey].folder = folder;
  return folder;
}

function srmFindBackupFile_(spreadsheet, folder, create) {
  var cacheKey = String(spreadsheet && typeof spreadsheet.getId === 'function' ? spreadsheet.getId() : 'sheet');
  SRM_BACKUP_CACHE[cacheKey] = SRM_BACKUP_CACHE[cacheKey] || {};
  if (SRM_BACKUP_CACHE[cacheKey].file) return SRM_BACKUP_CACHE[cacheKey].file;
  var metaSheet = spreadsheet && typeof spreadsheet.getSheetByName === 'function' ? spreadsheet.getSheetByName('Meta') : null;
  var meta = srmReadKeyValue_(metaSheet);
  var file = null;
  if (meta.BACKUP_FILE_ID) {
    try {
      var linked = DriveApp.getFileById(meta.BACKUP_FILE_ID);
      if (linked && !(typeof linked.isTrashed === 'function' && linked.isTrashed())) file = linked;
    } catch (error) {
      file = null;
    }
  }
  if (!file && folder && typeof folder.getFilesByName === 'function') {
    var files = folder.getFilesByName(SRM_BACKUP_NAME);
    while (files.hasNext()) {
      var candidate = files.next();
      if (!candidate || typeof candidate.isTrashed === 'function' && candidate.isTrashed()) continue;
      if (!file) file = candidate;
    }
  }
  if (!file && create && folder && typeof folder.createFile === 'function') {
    file = folder.createFile(SRM_BACKUP_NAME, '', 'application/json');
  }
  SRM_BACKUP_CACHE[cacheKey].file = file;
  return file;
}

function srmReadBackupText_(file) {
  if (!file || typeof file.getBlob !== 'function') throw new Error('JSON backup file is unavailable.');
  return file.getBlob().getDataAsString();
}

function srmWriteJsonBackup_(spreadsheet, state) {
  if (!srmIsValidState_(state)) throw new Error('Invalid SRM data state was supplied for JSON backup.');
  var content = JSON.stringify(state, null, 2);
  var folder = srmBackupFolder_(spreadsheet);
  var file = srmFindBackupFile_(spreadsheet, folder, true);
  if (!file) throw new Error('JSON backup file could not be created.');
  file.setContent(content);
  return { id: file.getId(), url: file.getUrl(), name: SRM_BACKUP_NAME };
}

function srmReadJsonBackup_(spreadsheet) {
  var folder = srmBackupFolder_(spreadsheet);
  var file = srmFindBackupFile_(spreadsheet, folder, false);
  return file ? srmReadBackupText_(file) : null;
}

function srmParseBackupState_(backupText) {
  if (!backupText) return null;
  try {
    var state = JSON.parse(backupText);
    return srmIsValidState_(state) ? state : null;
  } catch (error) {
    return null;
  }
}

function srmWriteState_(spreadsheet, state, previousState) {
  var ss = spreadsheet || srmGetSpreadsheet_();
  if (!ss || typeof ss.getSheetByName !== 'function') throw new Error('Spreadsheet is unavailable.');
  if (!srmIsValidState_(state)) throw new Error('Invalid SRM data state was supplied for saving.');
  timed_('write sheet', function () {
    srmEnsureTabularSheets_(ss);
    var baseline = srmIsValidState_(previousState) ? previousState : null;
    var collectionChanges = [
      ['PO_Lines', 'pos'],
      ['Arrivals', 'arrivals'],
      ['Mismatches', 'mismatches'],
      ['Material_Entries', 'materialEntries'],
      ['Invoice_Transactions', 'invoiceTransactions'],
      ['Finance_Submissions', 'financeSubmissions']
    ];
    collectionChanges.forEach(function (change) {
      var sheetName = change[0], key = change[1];
      var changed = !baseline || JSON.stringify(baseline[key] || []) !== JSON.stringify(state[key] || []);
      if (changed) writeSheet_(ss, sheetName, state[key] || []);
    });
    var counters = state.counters || {};
    srmWriteKeyValue_(ss, 'Counters', {
      'PO_LINE_COUNTER': counters.poLine || 0,
      'GRN_COUNTER': counters.grn === undefined || counters.grn === null ? 4999 : counters.grn,
      'DC_GRN_COUNTER': counters.dcGrn === undefined || counters.dcGrn === null ? 4999 : counters.dcGrn,
      'INVOICE_GRN_COUNTER': counters.invoiceGrn === undefined || counters.invoiceGrn === null ? 4999 : counters.invoiceGrn,
      'MATERIAL_COUNTER': counters.material || 0,
      'DC_TRACKING_COUNTER': counters.dcTracking || 0,
      'INVOICE_TRACKING_COUNTER': counters.invTracking || 0,
      'INVOICE_DC_COUNTER': counters.invoiceDc || 0
    });
    srmWriteKeyValue_(ss, 'Meta', {
      'STORAGE_KEY': SRM_STORAGE_KEY,
      'INITIALIZED': '1',
      'VERSION': state.version || 1,
      'UPDATED_AT': srmDateText_(new Date(), true),
      'DISPLAY_DATE': srmDateText_(new Date(), false),
      'SPREADSHEET_URL': srmSpreadsheetUrl_(ss),
      'BACKUP_FILE_NAME': SRM_BACKUP_NAME,
      'BACKUP_FILE_ID': '',
      'BACKUP_FILE_URL': ''
    });
    srmFlushSpreadsheet_();
  });
  srmInvalidateCache_();
}

function srmReadStateFromTables_(spreadsheet, options) {
  var ss = spreadsheet || srmGetSpreadsheet_();
  var allowBackupRead = options === true || !!(options && options.allowBackup);
  var headersValid = srmTabularHeadersValid_(ss);
  var metaSheet = ss && typeof ss.getSheetByName === 'function' ? ss.getSheetByName('Meta') : null;
  var meta = srmReadKeyValue_(metaSheet);
  var metaValid = srmMetaIsValid_(meta);
  var legacy = srmMaybeMigrateLegacy_(ss, meta);
  if (legacy) {
    srmWriteState_(ss, legacy);
    return legacy;
  }
  var backupText = null;
  if (allowBackupRead && (!headersValid || !metaValid)) {
    backupText = srmReadJsonBackup_(ss);
    var restored = srmParseBackupState_(backupText);
    if (restored && srmStateHasRows_(restored)) {
      srmWriteState_(ss, restored);
      return restored;
    }
  }
  if (!headersValid) srmEnsureTabularSheets_(ss);
  var state = srmReadTabularState_(ss, meta);
  if (allowBackupRead && !backupText && (!state || !srmStateHasRows_(state))) backupText = srmReadJsonBackup_(ss);
  var hydrated = srmParseBackupState_(backupText);
  if (hydrated && srmStateNeedsHydration_(state, hydrated)) {
    srmWriteState_(ss, hydrated);
    return hydrated;
  }
  if (state && srmStateHasRows_(state)) return state;
  if (hydrated && srmStateHasRows_(hydrated)) {
    srmWriteState_(ss, hydrated);
    return hydrated;
  }
  return state && srmIsValidState_(state) ? state : null;
}

function srmSheetGetItem_(key) {
  if (key !== SRM_STORAGE_KEY) return null;
  if (SRM_PENDING_STATE) return JSON.stringify(SRM_PENDING_STATE);
  var ss = srmGetSpreadsheet_();
  srmEnsureFreshStart_(ss);
  var state = srmReadStateFromTables_(ss);
  return state ? JSON.stringify(state) : null;
}

function srmSheetSetItem_(key, value) {
  if (key !== SRM_STORAGE_KEY) return;
  var state = null;
  try {
    state = typeof value === 'string' ? JSON.parse(value) : value;
  } catch (error) {
    throw new Error('Invalid SRM data payload.');
  }
  SRM_PENDING_STATE = state;
}

function srmFlushPendingState_() {
  if (!SRM_PENDING_STATE) return;
  var state = SRM_PENDING_STATE;
  SRM_PENDING_STATE = null;
  try {
    timed_('TOTAL save/commit', function () {
      var ss = srmGetSpreadsheet_();
      srmWriteState_(ss, state, SRM_ROLLBACK_STATE);
    });
    SRM_ROLLBACK_STATE = JSON.parse(JSON.stringify(state));
    srmInvalidateCache_();
  } catch (error) {
    SRM_PENDING_STATE = state;
    throw error;
  }
}

function srmResetEmptyState_() {
  return {
    version: 1,
    pos: [],
    arrivals: [],
    mismatches: [],
    materialEntries: [],
    invoiceTransactions: [],
    financeSubmissions: [],
    counters: { poLine: 0, grn: 4999, material: 0, dcTracking: 0, invTracking: 0, invoiceDc: 0 }
  };
}

function srmClearSheetRows_(sheet) {
  if (!sheet || typeof sheet.getLastRow !== 'function') return { cleared: 0, existed: false };
  var lastRow = Number(sheet.getLastRow()) || 0;
  var lastCol = typeof sheet.getLastColumn === 'function' ? Math.max(1, Number(sheet.getLastColumn()) || 1) : 1;
  if (lastRow <= 1) return { cleared: 0, existed: true };
  var rowsToDelete = lastRow - 1;
  try { sheet.getRange(2, 1, rowsToDelete, lastCol).clearContent(); } catch (e) { sheet.getRange(2, 1, rowsToDelete, lastCol).clearContents(); }
  // Delete data rows; keep header row. Sheets requires >=1 row total.
  var maxRows = typeof sheet.getMaxRows === 'function' ? Number(sheet.getMaxRows()) || lastRow : lastRow;
  if (rowsToDelete > 0 && maxRows - rowsToDelete >= 1) {
    sheet.deleteRows(2, rowsToDelete);
  }
  return { cleared: rowsToDelete, existed: true };
}

function resetAllDataOnce_() {
  var props = PropertiesService.getScriptProperties();
  var confirm = String(props.getProperty('RESET_CONFIRM') || '').trim();
  if (confirm !== 'YES_DELETE_ALL_DATA') {
    console.log('Reset blocked: set Script Property RESET_CONFIRM = YES_DELETE_ALL_DATA');
    return { ok: false, blocked: true, message: 'Reset blocked: set Script Property RESET_CONFIRM = YES_DELETE_ALL_DATA' };
  }

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var summary = { ok: false, backups: {}, rowsDeleted: {}, counters: {}, keptSheets: [], skippedSheets: [] };
  try {
    var ss = srmGetSpreadsheet_();
    var tz = SRM_TIME_ZONE || 'Asia/Kolkata';
    var stamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
    var ts = Utilities.formatDate(new Date(), tz, 'yyyyMMdd-HHmmss');

    // Auto-backup first. If either backup fails, STOP and change nothing.
    var folder = srmBackupFolder_(ss);
    var spreadsheetBackup;
    try {
      var ssFile = DriveApp.getFileById(ss.getId());
      spreadsheetBackup = ssFile.makeCopy('SRM auto backup before reset ' + stamp, folder);
    } catch (e) {
      throw new Error('Spreadsheet backup failed; reset aborted. ' + (e && e.message ? e.message : e));
    }
    var jsonBackup;
    try {
      var currentJsonFile = srmFindBackupFile_(ss, folder, false);
      if (!currentJsonFile) {
        // Ensure there is a JSON representation to copy
        var stateForBackup = srmReadStateFromTables_(ss, { allowBackup: true }) || srmEmptyState_();
        srmWriteJsonBackup_(ss, stateForBackup);
        currentJsonFile = srmFindBackupFile_(ss, folder, false);
      }
      if (!currentJsonFile) throw new Error('srm-data.json backup file unavailable');
      jsonBackup = currentJsonFile.makeCopy('srm-data-backup-' + ts + '.json', folder);
    } catch (e) {
      throw new Error('JSON backup failed; reset aborted. ' + (e && e.message ? e.message : e));
    }
    summary.backups.spreadsheet = { id: spreadsheetBackup.getId(), name: spreadsheetBackup.getName(), url: spreadsheetBackup.getUrl() };
    summary.backups.json = { id: jsonBackup.getId(), name: jsonBackup.getName(), url: jsonBackup.getUrl() };

    var dataSheets = ['PO_Lines', 'Arrivals', 'Invoice_Transactions', 'Mismatches', 'Material_Entries', 'Finance_Submissions'];
    dataSheets.forEach(function (name) {
      var sheet = ss.getSheetByName(name);
      if (!sheet) {
        summary.skippedSheets.push(name);
        console.log('Reset: sheet missing, skipped: ' + name);
        return;
      }
      var result = srmClearSheetRows_(sheet);
      summary.rowsDeleted[name] = result.cleared;
    });

    // Entry IDs are generated uniquely per saved line; only the GRN counter has a next value.
    var counters = { poLine: 0, grn: 4999, material: 0, dcTracking: 0, invTracking: 0, invoiceDc: 0 };
    srmWriteKeyValue_(ss, 'Counters', {
      'PO_LINE_COUNTER': counters.poLine,
      'GRN_COUNTER': counters.grn,
      'MATERIAL_COUNTER': counters.material,
      'DC_TRACKING_COUNTER': counters.dcTracking,
      'INVOICE_TRACKING_COUNTER': counters.invTracking,
      'INVOICE_DC_COUNTER': counters.invoiceDc
    });
    summary.counters = { grnNext: 5000, raw: counters };

    // Meta: keep as is; only update lastModified/backup timestamp if such fields exist.
    var metaSheet = ss.getSheetByName('Meta');
    var meta = srmReadKeyValue_(metaSheet);
    if (meta && typeof meta === 'object') {
      var now = srmDateText_(new Date(), true);
      var touched = false;
      ['UPDATED_AT', 'LAST_MODIFIED', 'LASTMODIFIED', 'BACKUP_AT', 'BACKUP_TIMESTAMP'].forEach(function (k) {
        if (Object.prototype.hasOwnProperty.call(meta, k)) { meta[k] = now; touched = true; }
      });
      if (Object.prototype.hasOwnProperty.call(meta, 'BACKUP_FILE_NAME')) { meta.BACKUP_FILE_NAME = SRM_BACKUP_NAME; touched = true; }
      if (Object.prototype.hasOwnProperty.call(meta, 'BACKUP_FILE_ID')) { meta.BACKUP_FILE_ID = summary.backups.json.id; touched = true; }
      if (Object.prototype.hasOwnProperty.call(meta, 'BACKUP_FILE_URL')) { meta.BACKUP_FILE_URL = summary.backups.json.url; touched = true; }
      if (touched) srmWriteKeyValue_(ss, 'Meta', meta);
    }

    // Overwrite srm-data.json with clean empty structure, keep same file ID/name.
    var emptyState = srmResetEmptyState_();
    var jsonWrite = srmWriteJsonBackup_(ss, emptyState);
    summary.backups.jsonOverwritten = { id: jsonWrite.id, name: jsonWrite.name, url: jsonWrite.url };

    // Clear caches
    try {
      var cache = CacheService.getScriptCache();
      if (cache && typeof cache.removeAll === 'function') {
        cache.removeAll(['vendors', 'products', 'openPoSummary'].map(function (n) { return srmCacheKey_(n); }));
      }
      srmInvalidateCache_();
    } catch (e) {
      summary.cacheWarning = String(e && e.message || e);
    }

    // Keep master data sheets; list them
    ['Vendors', 'Products', 'Vendor', 'Product', 'Master_Vendors', 'Master_Products'].forEach(function (name) {
      if (ss.getSheetByName(name)) { summary.keptSheets.push(name); console.log('Reset: kept ' + name); }
    });

    // Safety: consume confirmation
    props.deleteProperty('RESET_CONFIRM');
    SRM_PENDING_STATE = null;
    SRM_HEADER_CACHE = {};
    SRM_FORMAT_CACHE = {};
    SRM_BACKUP_CACHE = {};
    SRM_GRN_SNAPSHOT = null;
    SRM_ROLLBACK_STATE = null;
    memoryStore = null;
    appDataCache = null;

    summary.ok = true;
    console.log('SRM reset complete: ' + JSON.stringify(summary));
    return summary;
  } catch (err) {
    summary.ok = false;
    summary.error = String(err && err.message ? err.message : err);
    console.error('SRM reset failed: ' + summary.error);
    throw err;
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function backupToDrive_() {
  return timed_('TOTAL backupToDrive_', function () {
    var ss = srmGetSpreadsheet_();
    var state = timed_('read state for backup', function () {
      return srmReadStateFromTables_(ss);
    });
    if (!state || !srmIsValidState_(state)) throw new Error('No SRM state is available to back up.');
    var backup = timed_('write Drive JSON backup', function () { return srmWriteJsonBackup_(ss, state); });
    return {
      ok: true,
      id: backup.id,
      name: backup.name,
      url: backup.url,
      updatedAt: srmNowStamp_(),
      rowCount: state.pos.length + state.arrivals.length + state.invoiceTransactions.length
    };
  });
}

function installBackupTrigger_() {
  return timed_('TOTAL installBackupTrigger_', function () {
    var deleted = 0;
    var triggers = ScriptApp.getProjectTriggers();
    for (var i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'backupToDrive_') {
        ScriptApp.deleteTrigger(triggers[i]);
        deleted++;
      }
    }
    var trigger = ScriptApp.newTrigger('backupToDrive_').timeBased().everyMinutes(15).create();
    return { ok: true, deletedDuplicates: deleted, triggerId: trigger.getUniqueId() };
  });
}

var window = {
  localStorage: {
    getItem: function (key) { return srmSheetGetItem_(key); },
    setItem: function (key, value) { srmSheetSetItem_(key, value); }
  },
  crypto: {
    randomUUID: function () { return Utilities.getUuid(); }
  }
};

(function () {
  'use strict';

  var STORAGE_KEY = 'srm-local-store:v1';
  var EPS = 0.00001;
  var EPS_MONEY = 0.01;
  var EPS_PCT = 0.01;
  var memoryStore = null;
  var appDataCache = null;

  function clone(value) {
    return value === undefined || value === null ? value : JSON.parse(JSON.stringify(value));
  }

  function num(value) {
    var n = Number(value);
    return Number.isFinite(n) ? n : 0;
  }

  function numberOrZero(value, label) {
    var raw = String(value === null || value === undefined ? '' : value).trim();
    if (!raw || raw === '-') return 0;
    var parsed = Number(raw);
    if (!Number.isFinite(parsed)) throw new Error(label + ' must be a valid number.');
    return parsed;
  }

  function poMoneyInput(value, label) {
    var raw = String(value === null || value === undefined ? '' : value).trim();
    if (!raw) return 0;
    var parsed = Number(raw);
    if (!Number.isFinite(parsed) || Math.abs(parsed - poRoundMoney(parsed)) >= 0.000001) {
      throw new Error(label + ' must be a valid amount with up to 2 decimal places.');
    }
    return parsed;
  }

  function round(value, digits) {
    var factor = Math.pow(10, digits);
    var n = num(value);
    return Math.sign(n) * Math.round((Math.abs(n) + Number.EPSILON) * factor) / factor;
  }

  function r2(value) { return Math.round(num(value) * 100) / 100; }
  function r3(value) { return round(value, 4); }
  function r4(value) { return round(value, 4); }

  function pad(value, width) {
    return String(value).padStart(width, '0');
  }

  function padDate(value) {
    return pad(value, 2);
  }

  function isoDate(value) {
    if (value instanceof Date && !Number.isNaN(value.getTime())) {
      return Utilities.formatDate(value, 'Asia/Kolkata', 'yyyy-MM-dd');
    }
    return String(value || '').trim().slice(0, 10);
  }

  function stamp() {
    return Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
  }

  function uuid() {
    if (window.crypto && typeof window.crypto.randomUUID === 'function') return window.crypto.randomUUID();
    return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) {
      var r = Math.random() * 16 | 0;
      var v = c === 'x' ? r : (r & 0x3 | 0x8);
      return v.toString(16);
    });
  }

  function validIso(value) {
    var text = String(value || '').trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) return false;
    var parts = text.split('-').map(Number);
    var check = new Date(Date.UTC(parts[0], parts[1] - 1, parts[2]));
    return check.getUTCFullYear() === parts[0] && check.getUTCMonth() === parts[1] - 1 && check.getUTCDate() === parts[2];
  }

  function text(value) {
    var clean = String(value === null || value === undefined ? '' : value).trim().replace(/\s+/g, ' ');
    return /^[=+\-@]/.test(clean) ? "'" + clean : clean;
  }

function wholeRupeeDiscount(value) {
  var raw = String(value === null || value === undefined ? '' : value).trim();
  if (raw === '' || raw === '-') return 0;
  var n = Number(raw);
  if (!Number.isFinite(n) || n < 0) throw new Error('Discount must be a valid non-negative amount.');
  return r2(n);
}

function selectedInvoiceItems(items) {
  var selected = [];
  (Array.isArray(items) ? items : []).forEach(function (item) {
    if (item && item.selected !== false) selected.push(item);
  });
  return selected;
}

function normalizeGstMode(value) {
    return text(value).toLowerCase() === 'inclusive' ? 'inclusive' : 'exclusive';
  }

  function poRoundMoney(value) {
    var amount = num(value);
    return Math.sign(amount) * Math.round((Math.abs(amount) + Number.EPSILON) * 100) / 100;
  }

  function allocatePoMoney(total, weights) {
    var cents = Math.round((Math.abs(num(total)) + Number.EPSILON) * 100);
    var positiveWeights = weights.map(function (weight) { return Math.max(0, num(weight)); });
    var weightTotal = positiveWeights.reduce(function (sum, weight) { return sum + weight; }, 0);
    if (!positiveWeights.length) return [];
    if (!(weightTotal > 0)) positiveWeights = positiveWeights.map(function () { return 1; });
    weightTotal = positiveWeights.reduce(function (sum, weight) { return sum + weight; }, 0);
    var allocated = 0;
    return positiveWeights.map(function (weight, index) {
      var part = index === positiveWeights.length - 1
        ? cents - allocated
        : Math.round(cents * weight / weightTotal);
      allocated += part;
      return part / 100;
    });
  }

  function calculatePoMoney(lines, taxType, amount, taxableAmount, gstAmount, discount, roundOff, gstMode) {
    var items = lines.map(function (line) {
      return { amount: poRoundMoney(num(line.poQty) * num(line.poRate)) };
    });
    var amountTotal = poRoundMoney(amount);
    var taxableTotal = poRoundMoney(taxableAmount);
    var gstTotal = poRoundMoney(gstAmount);
    var discountAmount = poRoundMoney(discount);
    var mode = normalizeGstMode(gstMode);
    var cgst = taxType === 'Intra-State' ? poRoundMoney(gstTotal / 2) : 0;
    var sgst = taxType === 'Intra-State' ? poRoundMoney(gstTotal - cgst) : 0;
    var igst = taxType === 'Inter-State' ? gstTotal : 0;
    var lineTaxable = allocatePoMoney(taxableTotal, items.map(function (item) { return item.amount; }));
    var lineDiscount = allocatePoMoney(discountAmount, items.map(function (item) { return item.amount; }));
    var weights = lineTaxable.map(function (taxable, index) {
      return poRoundMoney(taxable * num(lines[index].poGst) / 100);
    });
    if (!(weights.reduce(function (sum, weight) { return sum + weight; }, 0) > 0)) weights = lineTaxable.slice();
    var lineCgst = taxType === 'Intra-State' ? allocatePoMoney(cgst, weights) : items.map(function () { return 0; });
    var lineSgst = taxType === 'Intra-State' ? allocatePoMoney(sgst, weights) : items.map(function () { return 0; });
    var lineIgst = taxType === 'Inter-State' ? allocatePoMoney(igst, weights) : items.map(function () { return 0; });
    var lineGst = items.map(function (_, index) {
      return poRoundMoney(lineCgst[index] + lineSgst[index] + lineIgst[index]);
    });
    var calculatedLines = items.map(function (item, index) {
      return {
        amount: item.amount,
        taxable: lineTaxable[index],
        gst: lineGst[index],
        cgst: lineCgst[index],
        sgst: lineSgst[index],
        igst: lineIgst[index],
        discount: lineDiscount[index],
        total: poRoundMoney(item.amount + lineGst[index] - lineDiscount[index])
      };
    });
    var total = mode === 'inclusive'
      ? amountTotal - discountAmount + poRoundMoney(roundOff)
      : amountTotal + gstTotal - discountAmount + poRoundMoney(roundOff);
    return {
      lines: calculatedLines,
      amount: amountTotal,
      taxableAmount: taxableTotal,
      gstAmount: poRoundMoney(cgst + sgst + igst),
      cgst: cgst,
      sgst: sgst,
      igst: igst,
      discount: poRoundMoney(discountAmount),
      gstMode: mode,
      roundOff: poRoundMoney(roundOff),
      total: poRoundMoney(total)
    };
  }

  function invoiceMoney(qty, rate, gst, discount, gstMode) {
    var inclusive = normalizeGstMode(gstMode) === 'inclusive';
    var lineAmount = r2(r4(qty) * num(rate));
    var taxableBase = inclusive ? r2(lineAmount / (1 + num(gst) / 100)) : lineAmount;
    var preGst = taxableBase;
    var discountAmount = Math.min(taxableBase, Math.max(0, wholeRupeeDiscount(discount)));
    var net = r2(Math.max(0, taxableBase - discountAmount));
    var halfRate = num(gst) / 2;
    var cgst = r2(net * halfRate / 100);
    var sgst = r2(net * halfRate / 100);
    var igst = r2(net * num(gst) / 100);
    var gstAmount = inclusive && discountAmount === 0
      ? r2(lineAmount - taxableBase)
      : r2(cgst + sgst);
    if (inclusive && discountAmount === 0) {
      igst = gstAmount; cgst = r2(gstAmount / 2); sgst = r2(gstAmount - cgst);
    } else {
      if (!(num(gst) > 0)) { gstAmount = 0; igst = 0; cgst = 0; sgst = 0; }
    }
    return {
      preGst: preGst,
      discount: discountAmount,
      net: net,
      gstAmount: gstAmount,
      cgst: cgst,
      sgst: sgst,
      igst: igst,
      total: r2(net + gstAmount),
      grandTotal: r2(net + gstAmount)
    };
  }

  function isRoundOff(value) {
    return text(value).toLowerCase().replace(/[\s._-]+/g, '') === 'roundoff';
  }

  function extractNum(value) {
    var match = String(value || '').match(/\d+/g);
    return match ? Number(match.join('')) : 0;
  }

  function nextId(prefix, values, width) {
    var max = 0;
    (values || []).forEach(function (value) {
      var id = String(value || '');
      if (id.indexOf(prefix) === 0) max = Math.max(max, extractNum(id.slice(prefix.length)));
    });
    return prefix + pad(max + 1, width);
  }

  function uniqueMaterialEntryId(values) {
    var used = {};
    (values || []).forEach(function (value) { var id = String(value || '').trim().toUpperCase(); if (id) used[id] = true; });
    var id = '';
    do {
      var ts = Date.now().toString(36).toUpperCase();
      var rand = Math.random().toString(36).slice(2, 6).toUpperCase();
      id = 'ME-' + ts + '-' + rand;
    } while (used[id]);
    return id;
  }

  function blankLine() {
    return {
      sl: 0, dept: '', po: '', poDate: '', vendor: '', product: '', category: '',
      poQty: 0, recQty: 0, pendQty: 0, invNo: '', invDate: '', invValue: 0,
      poValue: 0, pendPoValue: 0, dcNo: '', dcDate: '', recStatus: 'FULLY PENDING',
      lineNo: 0, lineId: '', packSize: '', poRate: 0, poGst: 0, poAmount: 0,
      poGstAmount: 0, poTotal: 0, invQty: 0, invRate: 0, invGst: 0, invAmount: 0,
      invGstAmount: 0, invTotal: 0, excessQty: 0, invoiceStatus: 'Not Entered',
      invQtyDiff: 0, invRateDiff: 0, invAmountDiff: 0, invGstDiff: 0,
      mismatchTypes: '', mismatchCount: 0, openMismatchCount: 0, mismatchStatus: 'None',
      openingRecQty: '', receiptCount: 0, lastReceiptOn: '', invRoundOff: 0,
      invDiscount: 0, invNetAmount: 0, discountSavings: 0,
      invGrandTotal: 0, invEntrySaved: '', invDcNo: '', invDcQty: 0, invNetQty: 0,
      invDcIncluded: 'No', acctQty: 0, pendAcctQty: 0, invReconStatus: 'Not Entered',
      poStatus: 'Open', closedOn: '', invTaxType: '', invAttachmentRef: '', invRemarks: '',
      poRoundOff: 0, poDiscount: 0, poTaxType: '', poAutoGstAmount: 0,
      poCgst: 0, poSgst: 0, poIgst: 0, poGstManual: false,
      poGstOverrideReason: '', poGrandTotal: 0,
      poDiscountTiming: '', poDiscountType: '', poDiscountPercent: 0,
      poLineDiscount: 0, poTaxableAmount: 0,
      poSummaryAmount: null, poSummaryTaxableAmount: null, poSummaryGstAmount: null,
      poSummaryCgst: null, poSummarySgst: null, poSummaryIgst: null,
      poSummaryGstMode: '', poSummaryTotal: null
    };
  }

  function seed() {
    return srmEmptyState_();
  }

  function backfillLegacyInvoiceArrivals(state) {
    var changed = false;
    (state.invoiceTransactions || []).forEach(function (invoice) {
      if (Array.isArray(invoice.linkedDcNos)) {
        if (invoice.dcBackfillVersion === 1) {
          delete invoice.dcBackfillVersion;
          changed = true;
        }
        return;
      }
      if (num(invoice.dcBackfillVersion) >= 1) return;
      invoice.dcBackfillVersion = 1;
      changed = true;

      var lineId = text(invoice.lineId);
      var dcNumbers = [];
      var reference = text(invoice.referenceDcNo || invoice.invDcNo);
      if (reference) {
        reference.split(',').forEach(function (value) {
          var dcNo = text(value);
          if (!dcNo) return;
          if (!dcNumbers.some(function (item) { return dcKey(item) === dcKey(dcNo); })) dcNumbers.push(dcNo);
        });
      }
      if (!lineId || !dcNumbers.length) return;

      var remaining = r4(num(invoice.invQty));
      if (remaining <= EPS) return;
      var candidates = (state.arrivals || []).filter(function (arrival) {
        if (arrival.receiptStatus !== 'Applied' || text(arrival.linkedLineId) !== lineId) return false;
        return dcNumbers.some(function (dcNo) { return dcKey(dcNo) === dcKey(arrival.dcNo); });
      });
      candidates.forEach(function (arrival) {
        if (remaining <= EPS) return;
        var openQty = r4(Math.max(num(arrival.recQty) - num(arrival.invoicedQty), 0));
        if (openQty <= EPS) return;
        var allocated = r4(Math.min(openQty, remaining));
        arrival.invoicedQty = r4(num(arrival.invoicedQty) + allocated);
        arrival.invoiceId = text(invoice.invoiceId) || arrival.invoiceId || '';
        arrival.invoicedInvNo = text(invoice.invNo) || arrival.invoicedInvNo || '';
        arrival.invoicedOn = text(invoice.invDate) ? text(invoice.invDate) + ' 12:00:00' : stamp();
        remaining = r4(remaining - allocated);
        changed = true;
      });
    });

    if (!changed) return false;
    var groupsByPo = {};
    (state.arrivals || []).forEach(function (arrival) {
      var po = text(arrival.linkedPo || '').toLowerCase();
      (groupsByPo[po] || (groupsByPo[po] = []));
    });
    Object.keys(groupsByPo).forEach(function (po) {
      var groups = dcGroupsForPo(state, po);
      var byKey = {};
      groups.forEach(function (group) { byKey[group.key] = group; });
      (state.arrivals || []).forEach(function (arrival) {
        if (text(arrival.linkedPo || '').toLowerCase() !== po) return;
        var group = byKey[dcKey(arrival.dcNo)];
        if (!group) return;
        var status = group.status === 'Closed' ? 'Closed'
          : group.status === 'Partially Invoiced' ? 'Partially Invoiced' : 'Open';
        if (text(arrival.invoiceStatus) !== status) {
          arrival.invoiceStatus = status;
          changed = true;
        }
        if (status === 'Closed' && !text(arrival.closedOn)) {
          arrival.closedOn = stamp();
          changed = true;
        }
      });
    });
    return changed;
  }

  function normalizeState(value) {
    var state = clone(value || {});
    state.version = Number(state.version) || 1;
    ['pos', 'arrivals', 'mismatches', 'materialEntries', 'invoiceTransactions', 'financeSubmissions'].forEach(function (key) {
      if (!Array.isArray(state[key])) state[key] = [];
    });
  var defaults = { poLine: 0, grn: 4999, dcGrn: 4999, invoiceGrn: 4999, material: 0, dcTracking: 0, invTracking: 0, invoiceDc: 0 };
  state.counters = state.counters && typeof state.counters === 'object' && !Array.isArray(state.counters) ? state.counters : {};
  Object.keys(defaults).forEach(function (key) {
    var current = state.counters[key];
    if (current === '' || current === null || current === undefined || !Number.isFinite(Number(current))) state.counters[key] = defaults[key];
    else state.counters[key] = Number(current);
  });
  // Backfill: if old single grn exists, seed both to at least that value to avoid clashes
  if (!Number.isFinite(state.counters.dcGrn)) state.counters.dcGrn = Math.max(4999, num(state.counters.grn));
  if (!Number.isFinite(state.counters.invoiceGrn)) state.counters.invoiceGrn = Math.max(4999, num(state.counters.grn));
  state.arrivals.concat(state.invoiceTransactions, state.materialEntries).forEach(function (record) {
    [record && record.grnNo, record && record.grn].forEach(function (value) {
      var match = String(value || '').match(/-(\d+)$/);
      if (match) {
        var n = Number(match[1]);
        // Heuristic: if record came from invoice context we can't always tell; keep both >= n
        state.counters.grn = Math.max(state.counters.grn, n);
        state.counters.dcGrn = Math.max(state.counters.dcGrn, n);
        state.counters.invoiceGrn = Math.max(state.counters.invoiceGrn, n);
      }
    });
  });
  state.counters.grn = Math.max(4999, num(state.counters.grn));
  state.counters.dcGrn = Math.max(4999, num(state.counters.dcGrn));
  state.counters.invoiceGrn = Math.max(4999, num(state.counters.invoiceGrn));
    return state;
  }

  function readStore() {
    if (memoryStore) { srmCaptureGrn_(memoryStore); return memoryStore; }
    try {
      var raw = window.localStorage.getItem(STORAGE_KEY);
      if (raw) {
        var parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
        if (srmIsValidState_(parsed)) {
          memoryStore = normalizeState(parsed);
          srmCaptureGrn_(memoryStore);
          if (backfillLegacyInvoiceArrivals(memoryStore)) commit();
          return memoryStore;
        }
      }
    } catch (error) {
      memoryStore = null;
    }
    memoryStore = seed();
    srmCaptureGrn_(memoryStore);
    commit();
    return memoryStore;
  }

  function commit() {
    if (!memoryStore) throw new Error('SRM data is not initialized.');
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(memoryStore));
    appDataCache = null;
    srmInvalidateCache_();
  }

  function apiSnapshotState() {
    return JSON.parse(JSON.stringify(readStore()));
  }

  function openingRecQty(line, receiptQty) {
    if (!(line.openingRecQty === '' || line.openingRecQty === undefined || line.openingRecQty === null)) return num(line.openingRecQty);
    return num(receiptQty) > EPS ? 0 : num(line.recQty);
  }

  function receiptStatus(poQty, receivedQty) {
    var po = r4(poQty);
    var received = r4(receivedQty);
    if (po <= EPS) return received > EPS ? 'OVER' : 'FULLY RECEIVED';
    if (received <= EPS) return 'FULLY PENDING';
    if (Math.abs(received - po) <= EPS) return 'FULLY RECEIVED';
    if (received < po) return 'PARTIALLY PENDING';
    return 'OVER';
  }

  function dcKey(value) {
    return text(value).trim().toLowerCase();
  }

  function arrivalDcStatus(arrival) {
    var qty = r4(num(arrival.recQty));
    var invoiced = r4(num(arrival.invoicedQty));
    if (text(arrival.invoiceStatus).toLowerCase() === 'closed' || (qty > EPS && invoiced >= qty - EPS)) return 'Closed';
    if (invoiced > EPS) return 'Partially Invoiced';
    return 'Open';
  }

  function dcGroupsForPo(state, po) {
    var target = text(po).toLowerCase();
    var lineById = {};
    state.pos.forEach(function (line) { if (line.lineId) lineById[line.lineId] = line; });
    var groups = {};
    state.arrivals.forEach(function (arrival) {
      if (arrival.receiptStatus !== 'Applied') return;
      var line = lineById[arrival.linkedLineId];
      var arrivalPo = text((line && line.po) || arrival.linkedPo || '').toLowerCase();
      var key = dcKey(arrival.dcNo);
      if (!key || (target && arrivalPo !== target)) return;
      var group = groups[key] || (groups[key] = {
        key: key, dcNo: text(arrival.dcNo), dcDate: text(arrival.dcDate), grnNo: text(arrival.grnNo),
        qty: 0, invoicedQty: 0, remainingQty: 0, lines: [], arrivals: []
      });
      group.qty = r4(group.qty + num(arrival.recQty));
      group.invoicedQty = r4(group.invoicedQty + num(arrival.invoicedQty));
      group.arrivals.push(arrival);
      var existing = group.lines.filter(function (item) { return item.lineId === arrival.linkedLineId; })[0];
      if (existing) existing.qty = r4(existing.qty + num(arrival.recQty));
      else group.lines.push({ lineId: arrival.linkedLineId, product: text((line && line.product) || arrival.product), qty: r4(num(arrival.recQty)) });
    });
    return Object.keys(groups).map(function (key) {
      var group = groups[key];
      group.remainingQty = r4(Math.max(group.qty - group.invoicedQty, 0));
      group.status = group.remainingQty <= EPS ? 'Closed' : group.invoicedQty > EPS ? 'Partially Invoiced' : 'Open';
      return group;
    });
  }

  function resolveArrivalLineId(arrival, lines) {
    var byId = {};
    (lines || []).forEach(function (line) { if (line.lineId) byId[line.lineId] = line; });
    var direct = arrival.linkedLineId && byId[arrival.linkedLineId];
    if (direct) return direct.lineId;
    var po = text(arrival.linkedPo || '').toLowerCase();
    var product = text(arrival.product || '').toLowerCase();
    if (!po || !product) return '';
    var matches = (lines || []).filter(function (line) {
      return text(line.po).toLowerCase() === po && text(line.product).toLowerCase() === product;
    });
    return matches.length === 1 ? matches[0].lineId : '';
  }

  function receiptAggFrom(arrivals, lines) {
    var agg = {};
    (arrivals || []).forEach(function (arrival) {
      if (arrival.receiptStatus !== 'Applied') return;
      var lineId = resolveArrivalLineId(arrival, lines);
      if (!lineId) return;
      var entry = agg[lineId] || (agg[lineId] = { qty: 0, count: 0, last: '' });
      entry.qty = r4(entry.qty + num(arrival.recQty));
      entry.count++;
      if (String(arrival.appliedOn || '') > entry.last) entry.last = String(arrival.appliedOn);
    });
    return agg;
  }

  function effectiveInvoices() {
    return readStore().invoiceTransactions.map(function (transaction) {
      var copy = clone(transaction);
      copy.invDcNo = String(copy.referenceDcNo || '').trim();
      copy.linkedDcNos = Array.isArray(copy.linkedDcNos) ? copy.linkedDcNos.map(function (value) { return text(value); }).filter(Boolean)
        : copy.invDcNo ? copy.invDcNo.split(',').map(function (value) { return value.trim(); }).filter(Boolean) : [];
      copy.invTaxType = String(copy.taxType || '').trim();
      copy.invRemarks = String(copy.remarks || '').trim();
      copy.invAttachmentRef = String(copy.attachmentRef || '').trim();
      var finance = financeByInvoiceId()[String(copy.invoiceId || '').trim()];
      copy.financeSentStatus = finance && String(finance.sentStatus).trim() === 'Sent' ? 'Sent' : 'Pending';
      copy.financeSentDate = copy.financeSentStatus === 'Sent' && finance ? finance.sentDate : '';
      return copy;
    });
  }

  function invoiceAggFrom(transactions) {
    var agg = {};
    var roundOffSeen = {};
    (transactions || []).forEach(function (invoice) {
      if (!invoice.lineId) return;
      var entry = agg[invoice.lineId] || (agg[invoice.lineId] = {
        qty: 0, amount: 0, net: 0, discount: 0, gstAmount: 0, total: 0, roundOff: 0, count: 0,
        rate: 0, gst: 0, invNo: '', invDate: '', invDcNo: '', invTaxType: '', linkedDcNos: []
      });
      var invoiceRoundOff = num(invoice.invRoundOff);
      var invoiceDiscount = num(invoice.invDiscount);
      var roundOffKey = String(invoice.invoiceId || invoice.transactionId || '');
      if (roundOffKey && (Math.abs(invoiceRoundOff) > 0 || Math.abs(invoiceDiscount) > 0)) {
        if (roundOffSeen[roundOffKey]) { invoiceRoundOff = 0; invoiceDiscount = 0; }
        else roundOffSeen[roundOffKey] = true;
      }
      entry.qty = r4(entry.qty + num(invoice.invQty));
      entry.amount = r2(entry.amount + num(invoice.invAmount));
      entry.net = r2(entry.net + (invoice.invNetAmount === undefined ? r2(num(invoice.invAmount) - invoiceDiscount) : num(invoice.invNetAmount)));
      entry.discount = r2(entry.discount + invoiceDiscount);
      entry.gstAmount = r2(entry.gstAmount + num(invoice.invGstAmount));
      entry.total = r2(entry.total + num(invoice.invTotal));
      entry.roundOff = r2(entry.roundOff + invoiceRoundOff);
      entry.count++;
      if (num(invoice.invQty) > EPS) {
        entry.rate = num(invoice.invRate);
        entry.gst = num(invoice.invGst);
      }
      if (invoice.invNo) entry.invNo = invoice.invNo;
      if (invoice.invDate) entry.invDate = invoice.invDate;
      if (invoice.invDcNo) entry.invDcNo = invoice.invDcNo;
      var invoiceDcNumbers = Array.isArray(invoice.linkedDcNos)
        ? invoice.linkedDcNos
        : String(invoice.invDcNo || '').split(',');
      invoiceDcNumbers.forEach(function (value) {
        var dcNo = text(value);
        if (!dcNo) return;
        if (!entry.linkedDcNos.some(function (existing) { return dcKey(existing) === dcKey(dcNo); })) {
          entry.linkedDcNos.push(dcNo);
        }
      });
      if (invoice.invTaxType) entry.invTaxType = invoice.invTaxType;
    });
    return agg;
  }

  function financeByInvoiceId() {
    var map = {};
    readStore().financeSubmissions.forEach(function (finance) {
      var id = String(finance.invoiceId || '').trim();
      if (id && !map[id]) map[id] = finance;
    });
    return map;
  }

  function computeMismatches(line) {
    var out = [];
    if (num(line.recQty) > num(line.poQty) + EPS) {
      out.push({ type: 'Over Received', poValue: num(line.poQty), actualValue: num(line.recQty), difference: r3(num(line.recQty) - num(line.poQty)), unit: 'Qty' });
    }
    var comparable = num(line.invQty) > EPS || num(line.invRate) > 0 || num(line.invGst) > 0;
    if (num(line.invQty) > num(line.poQty) + EPS) {
      out.push({ type: 'Over Invoiced', poValue: num(line.poQty), actualValue: num(line.invQty), difference: r3(num(line.invQty) - num(line.poQty)), unit: 'Qty' });
    }
    if (comparable) {
      if (Math.abs(num(line.invRate) - num(line.poRate)) > EPS_MONEY) {
        out.push({ type: 'Invoice Rate Mismatch', poValue: num(line.poRate), actualValue: num(line.invRate), difference: r2(num(line.invRate) - num(line.poRate)), unit: '₹/unit' });
      }
      if (Math.abs(num(line.invAmountDiff)) > EPS_MONEY) {
        out.push({ type: 'Invoice Amount Mismatch', poValue: num(line.poAmount), actualValue: num(line.invAmount), difference: r2(num(line.invAmountDiff)), unit: '₹' });
      }
      if (Math.abs(num(line.invGst) - num(line.poGst)) > EPS_PCT) {
        out.push({ type: 'Invoice GST Mismatch', poValue: num(line.poGst), actualValue: num(line.invGst), difference: r2(num(line.invGst) - num(line.poGst)), unit: '%' });
      }
    }
    return out;
  }

  function syncMismatchesForLine(line) {
    var state = readStore();
    var current = computeMismatches(line);
    var now = stamp();
    var activeKeys = {};
    var changed = false;

    current.forEach(function (issue) {
      var key = line.lineId + '|' + issue.type;
      activeKeys[key] = true;
      var log = state.mismatches.filter(function (item) { return String(item.key) === key; })[0];
      if (!log) {
        log = {
          id: nextId('MM-', state.mismatches.map(function (item) { return item.id; }), 4),
          key: key, lineId: line.lineId, po: line.po, product: line.product, invNo: line.invNo || '',
          type: issue.type, poValue: issue.poValue, actualValue: issue.actualValue,
          difference: issue.difference, unit: issue.unit, remarks: '', resolution: 'Open',
          active: true, detectedOn: now, updatedOn: now, resolvedOn: ''
        };
        state.mismatches.push(log);
        changed = true;
      } else {
        var valuesChanged = r2(log.poValue) !== r2(issue.poValue) ||
          r2(log.actualValue) !== r2(issue.actualValue) ||
          r2(log.difference) !== r2(issue.difference);
        var metadataChanged = String(log.po || '') !== String(line.po || '') ||
          String(log.product || '') !== String(line.product || '') ||
          String(log.invNo || '') !== String(line.invNo || '') ||
          String(log.unit || '') !== String(issue.unit || '');
        var wasInactive = !log.active;
        if (valuesChanged || wasInactive) {
          log.resolution = 'Open';
          log.resolvedOn = '';
          changed = true;
        }
        log.poValue = issue.poValue;
        log.actualValue = issue.actualValue;
        log.difference = issue.difference;
        log.unit = issue.unit;
        log.active = true;
        if (valuesChanged || metadataChanged || wasInactive) {
          log.updatedOn = now;
          changed = true;
        }
      }
      log.po = line.po;
      log.product = line.product;
      log.invNo = line.invNo || '';
    });

    state.mismatches.forEach(function (log) {
      if (log.lineId === line.lineId && !activeKeys[log.key] && log.active) {
        log.active = false;
        log.updatedOn = now;
        changed = true;
      }
    });

    if (changed) commit();
    var active = state.mismatches.filter(function (log) { return log.lineId === line.lineId && log.active; });
    return {
      types: active.map(function (log) { return log.type; }).join(' | '),
      count: active.length,
      open: active.filter(function (log) { return String(log.resolution || '').toLowerCase() !== 'resolved'; }).length
    };
  }

  function normalizeLine(base, receiptAgg, invoiceAgg) {
    var line = clone(base);
    var agg = receiptAgg || { qty: 0, count: 0, last: '' };
    var ia = invoiceAgg && num(invoiceAgg.count) > 0 ? invoiceAgg : null;

    line.poQty = num(base.poQty);
    line.openingRecQty = openingRecQty(base, agg.qty);
    line.invQty = ia ? r4(ia.qty) : num(base.invQty);
    line.invRate = ia && ia.qty > EPS ? r4(ia.rate) : num(base.invRate);
    line.invGst = ia && ia.qty > EPS ? r2(ia.gst) : num(base.invGst);
    line.invEntrySaved = String(base.invEntrySaved || '').toLowerCase() === 'yes' ? 'Yes' : (base.invEntrySaved || '');
    line.invTaxType = String((ia && ia.invTaxType) || base.invTaxType || '').trim();
    line.invAttachmentRef = String(base.invAttachmentRef || '').trim();
    line.invRemarks = String(base.invRemarks || '').trim();

    var invoiceEntered = line.invEntrySaved === 'Yes' || line.invQty > EPS || line.invRate > 0 || line.invGst > 0;
    var invoiceComparable = line.invQty > EPS || line.invRate > 0 || line.invGst > 0;
    var receivedQty = r4(line.openingRecQty + num(agg.qty));

    line.recQty = receivedQty;
    line.pendQty = r4(line.poQty - receivedQty);
    line.excessQty = r4(Math.max(receivedQty - line.poQty, 0));
    line.recStatus = receivedQty < EPS ? 'FULLY PENDING'
      : receivedQty < line.poQty - EPS ? 'PARTIALLY PENDING'
        : Math.abs(receivedQty - line.poQty) <= EPS ? 'FULLY RECEIVED' : 'OVER RECEIVED MISMATCH';

    line.invDcNo = String((ia && ia.invDcNo) || base.invDcNo || '').trim();
    line.linkedDcNos = ia && Array.isArray(ia.linkedDcNos) ? ia.linkedDcNos.slice() : [];
    if (ia && ia.invNo) {
      line.invNo = ia.invNo;
      line.invDate = ia.invDate;
    }
    line.invDcIncluded = invoiceEntered ? 'Yes' : (String(base.invDcIncluded || '').toLowerCase() === 'yes' ? 'Yes' : 'No');
    line.invDcQty = 0;
    line.invNetQty = line.invQty;
    line.remainingInvoiceQty = line.invNetQty;
    line.additionalPhysicalQty = r4(Math.max(line.invQty - receivedQty, 0));

    line.materialQty = receivedQty;
    line.materialBalance = r4(line.poQty - receivedQty);
    line.materialStatus = receiptStatus(line.poQty, receivedQty);
    line.accountedQty = line.materialQty;
    line.accountedBalance = line.materialBalance;
    line.accountedStatus = line.materialStatus;
    line.acctQty = line.materialQty;
    line.pendAcctQty = line.materialBalance;
    line.excessAcctQty = r4(Math.max(receivedQty - line.poQty, 0));
    line.invoiceBalance = r4(line.poQty - line.invQty);
    line.invReconStatus = !invoiceEntered ? 'Not Entered'
      : line.invQty > line.poQty + EPS ? 'Over Invoiced'
        : line.invQty < line.poQty - EPS ? 'Partially Invoiced' : 'Fully Invoiced';
    line.poStatus = String(base.poStatus || '').trim() || 'Open';
    line.closedOn = base.closedOn || '';

    line.poRate = num(base.poRate);
    line.poGst = num(base.poGst);
    line.poGstMode = normalizeGstMode(base.poGstMode);
    line.poRoundOff = r2(num(base.poRoundOff));
    line.poTaxType = text(base.poTaxType);
    if (line.poTaxType === 'Intra-State' || line.poTaxType === 'Inter-State') {
      line.poAmount = poRoundMoney(num(base.poAmount));
      line.poGstAmount = poRoundMoney(num(base.poGstAmount));
      line.poTotal = poRoundMoney(num(base.poTotal));
      line.poAutoGstAmount = poRoundMoney(num(base.poAutoGstAmount));
      line.poCgst = poRoundMoney(num(base.poCgst));
      line.poSgst = poRoundMoney(num(base.poSgst));
      line.poIgst = poRoundMoney(num(base.poIgst));
      line.poGstManual = base.poGstManual === true || String(base.poGstManual).toUpperCase() === 'TRUE';
      line.poGstOverrideReason = text(base.poGstOverrideReason);
      line.poGrandTotal = poRoundMoney(num(base.poGrandTotal));
      line.poDiscountTiming = text(base.poDiscountTiming);
      line.poDiscountType = text(base.poDiscountType);
      line.poDiscountPercent = poRoundMoney(num(base.poDiscountPercent));
      line.poLineDiscount = poRoundMoney(num(base.poLineDiscount));
      line.poTaxableAmount = poRoundMoney(num(base.poTaxableAmount));
      ['poSummaryAmount', 'poSummaryTaxableAmount', 'poSummaryGstAmount',
        'poSummaryCgst', 'poSummarySgst', 'poSummaryIgst', 'poSummaryTotal'].forEach(function (key) {
        line[key] = base[key] === '' || base[key] === null || base[key] === undefined
          ? null : poRoundMoney(num(base[key]));
      });
      line.poSummaryGstMode = text(base.poSummaryGstMode);
    } else if (line.poRate > 0) {
      if (line.poGstMode === 'inclusive' && base.poAmount !== undefined && base.poAmount !== null && base.poAmount !== '' &&
          base.poGstAmount !== undefined && base.poGstAmount !== null && base.poGstAmount !== '' &&
          base.poTotal !== undefined && base.poTotal !== null && base.poTotal !== '') {
        line.poAmount = r2(base.poAmount);
        line.poGstAmount = r2(base.poGstAmount);
        line.poTotal = r2(base.poTotal);
      } else {
        line.poAmount = r2(line.poQty * line.poRate);
        line.poGstAmount = r2(line.poAmount * line.poGst / 100);
        line.poTotal = r2(line.poAmount + line.poGstAmount);
      }
    } else {
      line.poAmount = num(base.poAmount) || num(base.poValue);
      line.poGstAmount = num(base.poGstAmount);
      line.poTotal = num(base.poTotal) || num(base.poValue) || line.poAmount;
    }
    line.poValue = line.poTotal;

    if (ia) {
      line.invAmount = r2(ia.amount);
      line.invGstAmount = r2(ia.gstAmount);
      line.invTotal = r2(ia.total);
    } else if (line.invRate > 0) {
      line.invAmount = r2(line.invQty * line.invRate);
      line.invGstAmount = r2(line.invAmount * line.invGst / 100);
      line.invTotal = r2(line.invAmount + line.invGstAmount);
    } else {
      line.invAmount = num(base.invAmount) || num(base.invValue);
      line.invGstAmount = num(base.invGstAmount);
      line.invTotal = num(base.invTotal) || num(base.invValue) || line.invAmount;
    }
    line.invValue = line.invTotal;
    line.invDiscount = ia ? r2(ia.discount) : r2(num(base.invDiscount));
    line.invNetAmount = ia ? r2(ia.net) : r2(Math.max(0, line.invAmount - line.invDiscount));
    line.invRoundOff = ia ? r2(ia.roundOff) : r2(num(base.invRoundOff));
    line.invGrandTotal = ia ? r2(ia.total + ia.roundOff) : r2(num(base.invGrandTotal));
    line.pendPoValue = r2(line.poTotal - line.invTotal - line.invRoundOff);
    line.discountSavings = 0;

    line.invQtyDiff = 0;
    line.invRateDiff = invoiceComparable ? r2(line.invRate - line.poRate) : 0;
    line.invAmountDiff = invoiceComparable && Math.abs(line.invQty - line.poQty) <= EPS ? r2(line.invAmount - line.poAmount) : 0;
    line.invGstDiff = invoiceComparable ? r2(line.invGst - line.poGst) : 0;
    var overInvoiced = line.invQty > line.poQty + EPS;
    line.invoiceStatus = !invoiceComparable ? 'Not Entered'
      : (overInvoiced || Math.abs(line.invRateDiff) > EPS_MONEY || Math.abs(line.invAmountDiff) > EPS_MONEY || Math.abs(line.invGstDiff) > EPS_PCT)
        ? 'Invoice Mismatch' : 'Matched';

    line.receiptCount = num(agg.count);
    line.lastReceiptOn = agg.last || '';

    var summary = syncMismatchesForLine(line);
    line.mismatchTypes = summary.types;
    line.mismatchCount = summary.count;
    line.openMismatchCount = summary.open;
    line.mismatchStatus = summary.open ? 'Open Mismatch' : summary.count ? 'Resolved Mismatch' : 'None';
    return line;
  }

  function lineCompletion(line) {
    var poQty = r4(num(line.poQty));
    var receiptQty = r4(num(line.materialQty !== undefined ? line.materialQty : line.recQty));
    var invoiceQty = r4(num(line.invoiceQtyTotal !== undefined ? line.invoiceQtyTotal : line.invQty));
    var materialReceived = poQty > EPS && receiptQty >= poQty - EPS;
    var invoiceFull = poQty > EPS && invoiceQty >= poQty - EPS && invoiceQty <= poQty + EPS;
    var directInvoiceComplete = poQty > EPS && receiptQty <= EPS && invoiceFull;
    var over = receiptQty > poQty + EPS || invoiceQty > poQty + EPS || r4(num(line.invoiceBalance)) < -EPS;
    var openMismatch = num(line.openMismatchCount) > 0;
    var moneySettled = Math.abs(r2(num(line.pendPoValue))) <= EPS_MONEY ||
      (invoiceFull && num(line.discountSavings) > 0);
    var invoiceStarted = invoiceQty > EPS;
    var partialInvoice = invoiceStarted && invoiceQty < poQty - EPS;
    var complete = !over && !openMismatch && invoiceFull && moneySettled && (materialReceived || directInvoiceComplete);
    var status = over || openMismatch ? 'OVER / MISMATCH'
      : complete ? 'Invoice All OK'
        : partialInvoice ? 'PARTIALLY PENDING'
          : materialReceived && !invoiceFull ? 'Invoice Pending' : 'PENDING';
    return {
      complete: complete,
      status: status,
      invoiceStatus: invoiceQty <= EPS ? 'Not Entered' : invoiceQty > poQty + EPS ? 'Over Invoiced' : invoiceQty < poQty - EPS ? 'Partially Invoiced' : 'Fully Invoiced'
    };
  }

  function applyPoDiscounts(lines) {
    var groups = {};
    lines.forEach(function (line) {
      var key = String(line.po || '').toLowerCase();
      if (key) (groups[key] || (groups[key] = [])).push(line);
    });
    Object.keys(groups).forEach(function (key) {
      var ordered = groups[key].sort(function (a, b) { return num(a.lineNo) - num(b.lineNo); });
      if (ordered.some(function (line) {
        return line.poTaxType === 'Intra-State' || line.poTaxType === 'Inter-State' ||
          line.poDiscountTiming === 'Before GST' || line.poDiscountTiming === 'After GST';
      })) return;
      var remaining = r2(ordered.reduce(function (total, line) { return total + num(line.poDiscount); }, 0));
      ordered.forEach(function (line) {
        var mode = line.poGstMode || line.gstMode;
        var inclusive = normalizeGstMode(mode) === 'inclusive';
        var gross = r2(num(line.poQty) * num(line.poRate));
        var taxableBase = inclusive ? r2(gross / (1 + num(line.poGst) / 100)) : gross;
        var applied = r2(Math.min(remaining, taxableBase));
        remaining = r2(Math.max(0, remaining - applied));
        line.poAmount = r2(taxableBase - applied);
        line.poGstAmount = inclusive && applied === 0
          ? r2(gross - taxableBase)
          : r2(line.poAmount * num(line.poGst) / 100);
        line.poTotal = r2(line.poAmount + line.poGstAmount);
        line.poValue = line.poTotal;
      });
    });
  }

  function derive() {
    var state = readStore();
    var receiptAgg = receiptAggFrom(state.arrivals, state.pos);
    var invoiceAgg = invoiceAggFrom(effectiveInvoices());
    var lines = state.pos.filter(function (line) { return line.po && !isRoundOff(line.product); })
      .map(function (base) { return normalizeLine(base, receiptAgg[base.lineId], invoiceAgg[base.lineId]); });
    applyPoDiscounts(lines);
    var poRoundOffApplied = {};
    lines.forEach(function (line) {
      var key = String(line.po || '').toLowerCase();
      var adjustment = 0;
      if (key && !poRoundOffApplied[key]) {
        adjustment = r2(num(line.poRoundOff));
        poRoundOffApplied[key] = true;
      }
      var invoiceAggregate = invoiceAgg[line.lineId] || null;
      // Match the displayed invoice value; PO-line invoice fields may be stale without a transaction.
      var invoiceValue = invoiceAggregate ? r2(invoiceAggregate.total + invoiceAggregate.roundOff) : 0;
      var pending = r2(line.poTotal + adjustment - invoiceValue);
      var roundingTolerance = r2(0.01 * Math.max(1, invoiceAggregate ? num(invoiceAggregate.count) : 0));
      var priceConcession = num(line.invDiscount) > EPS_MONEY ||
        Math.abs(num(line.invRate) - num(line.poRate)) > EPS_MONEY;
      var fullyInvoiced = num(line.invQty) > EPS &&
        Math.abs(r4(num(line.poQty) - num(line.invQty))) <= EPS;
      line.discountSavings = fullyInvoiced && priceConcession && pending > EPS_MONEY ? pending : 0;
      line.pendPoValue = Math.abs(pending) <= roundingTolerance || line.discountSavings > 0 ? 0 : pending;
    });

    lines.forEach(function (line) {
      var agg = invoiceAgg[line.lineId];
      line.invoiceNos = agg && agg.invNo ? agg.invNo : '';
      line.invoiceQtyTotal = agg ? r4(agg.qty) : num(line.invQty);
      line.invoiceBalance = r4(num(line.poQty) - num(line.invoiceQtyTotal));
      line.invoiceValueTotal = r2(agg ? agg.total + agg.roundOff : 0);
      var dcQty = r4(num(line.materialQty));
      var invoiceQty = r4(num(line.invoiceQtyTotal));
      var directInvoiceQty = r4(Math.max(invoiceQty - dcQty, 0));
      var pendingInvoiceQty = pendingInvoiceConfirmationQty(state, line.po, line.lineId);
      var materialQty = r4(dcQty + directInvoiceQty + pendingInvoiceQty);
      var materialBalance = r4(num(line.poQty) - materialQty);
      var materialStatus = receiptStatus(num(line.poQty), materialQty);
      line.dcQty = dcQty;
      line.materialQty = materialQty;
      line.physicalQty = materialQty;
      line.receivedQty = materialQty;
      line.receiptQty = materialQty;
      line.directInvoiceQty = directInvoiceQty;
      line.additionalPhysicalQty = directInvoiceQty;
      line.pendingQty = materialBalance;
      line.pendQty = materialBalance;
      line.materialBalance = materialBalance;
      line.materialStatus = materialStatus;
      line.accountedQty = materialQty;
      line.accountedBalance = materialBalance;
      line.accountedStatus = materialStatus;
      line.acctQty = materialQty;
      line.pendAcctQty = materialBalance;
      line.recStatus = materialStatus;
      var completion = lineCompletion(line);
      line.poLineComplete = completion.complete;
      line.invoiceStatus = completion.status;
      line.invReconStatus = completion.invoiceStatus;

      var base = state.pos.filter(function (item) { return item.lineId === line.lineId; })[0];
      if (base) {
        var nextStatus = completion.complete ? 'Closed' : 'Open';
        var nextClosedOn = completion.complete ? (base.closedOn || stamp()) : '';
        if (String(base.poStatus || '') !== nextStatus || String(base.closedOn || '') !== String(nextClosedOn)) {
          base.poStatus = nextStatus;
          base.closedOn = nextClosedOn;
          commit();
        }
        line.poStatus = nextStatus;
        line.closedOn = nextClosedOn;
      }
    });

    var groups = {};
    lines.forEach(function (line) {
      (groups[line.po] || (groups[line.po] = [])).push(line);
    });
    Object.keys(groups).forEach(function (po) {
      var group = groups[po];
      var materialQty = group.reduce(function (total, line) { return total + num(line.materialQty); }, 0);
      var ordered = group.reduce(function (total, line) { return total + num(line.poQty); }, 0);
      var invoicedQty = group.reduce(function (total, line) { return total + num(line.invoiceQtyTotal); }, 0);
      var allMaterialReceived = group.every(function (line) { return Math.abs(num(line.materialQty) - num(line.poQty)) <= EPS; });
      var allInvoiced = group.every(function (line) { return Math.abs(num(line.invoiceQtyTotal) - num(line.poQty)) <= EPS; });
      var allComplete = group.every(function (line) { return !!line.poLineComplete; });
      var anyOver = group.some(function (line) { return String(line.invoiceStatus) === 'OVER / MISMATCH' || num(line.openMismatchCount) > 0 || num(line.invoiceBalance) < -EPS; });
      var anyPartial = group.some(function (line) { return String(line.invoiceStatus) === 'PARTIALLY PENDING'; });
      var anyPendingInvoice = group.some(function (line) { return String(line.invoiceStatus) === 'Invoice Pending' || String(line.invoiceStatus) === 'PENDING'; });
      var status = anyOver ? 'OVER / MISMATCH'
        : allComplete ? 'CLOSED'
          : anyPartial ? 'PARTIALLY PENDING'
            : anyPendingInvoice ? (allMaterialReceived ? 'Invoice Pending' : 'PENDING')
              : 'PENDING';
      group.forEach(function (line) {
        line.poMaterialStatus = status;
        line.poMaterialBalance = r4(ordered - materialQty);
        line.poInvoiceStatus = allInvoiced ? 'FULLY INVOICED' : invoicedQty <= EPS ? 'NOT INVOICED' : 'PARTIALLY INVOICED';
        line.poInvoiceBalance = r4(ordered - invoicedQty);
      });
    });

    var stats = {};
    state.mismatches.forEach(function (mismatch) {
      if (!mismatch.active || !mismatch.lineId) return;
      var entry = stats[mismatch.lineId] || (stats[mismatch.lineId] = { types: [], count: 0, open: 0 });
      entry.types.push(mismatch.type);
      entry.count++;
      if (String(mismatch.resolution || '').toLowerCase() !== 'resolved') entry.open++;
    });
    lines.forEach(function (line) {
      var entry = stats[line.lineId];
      if (!entry) return;
      line.mismatchTypes = entry.types.join(' | ');
      line.mismatchCount = entry.count;
      line.openMismatchCount = entry.open;
      line.mismatchStatus = entry.open ? 'Open Mismatch' : 'Resolved Mismatch';
    });
    return lines;
  }

  function dataPatch(extra) {
    var state = readStore();
    return {
      spreadsheetUrl: srmSpreadsheetUrl_(),
      lines: clone(derive()),
      arrivals: clone(state.arrivals),
      mismatches: clone(state.mismatches),
      materialEntries: materialEntriesWithLinkStatus(state.materialEntries),
      finance: clone(state.financeSubmissions),
      invoices: {
        transactions: clone(state.invoiceTransactions),
        finance: clone(state.financeSubmissions)
      }
    };
  }

  function cachedReferenceData(state, lines) {
    var vendors = srmCacheGet_('vendors');
    if (!vendors) {
      var vendorSeen = {};
      vendors = [];
      lines.concat(state.pos || []).forEach(function (line) {
        var vendor = text(line && line.vendor);
        if (!vendor || vendorSeen[vendor.toLowerCase()]) return;
        vendorSeen[vendor.toLowerCase()] = true;
        vendors.push(vendor);
      });
      vendors.sort();
      srmCacheSet_('vendors', vendors);
    }
    var products = srmCacheGet_('products');
    if (!products) {
      var productSeen = {};
      products = [];
      lines.concat(state.pos || []).forEach(function (line) {
        var product = text(line && line.product);
        if (!product || productSeen[product.toLowerCase()]) return;
        productSeen[product.toLowerCase()] = true;
        products.push(product);
      });
      products.sort();
      srmCacheSet_('products', products);
    }
    var openPoSummary = srmCacheGet_('openPoSummary');
    if (!openPoSummary) {
      var byPo = {};
      lines.forEach(function (line) {
        var po = text(line && line.po);
        if (!po || String(line.poStatus || '').toLowerCase() === 'closed') return;
        var item = byPo[po] || (byPo[po] = {
          po: po,
          vendor: text(line.vendor),
          lineCount: 0,
          pendingQty: 0,
          pendingValue: 0
        });
        item.lineCount++;
        item.pendingQty = r4(item.pendingQty + num(line.invoiceBalance));
        item.pendingValue = r2(item.pendingValue + num(line.pendPoValue) + num(line.poRoundOff));
      });
      openPoSummary = Object.keys(byPo).sort().map(function (key) { return byPo[key]; });
      srmCacheSet_('openPoSummary', openPoSummary);
    }
    return { vendors: vendors, products: products, openPoSummary: openPoSummary };
  }

  function appData() {
    var state = readStore();
    var cacheKey = [
      state.pos.length, state.arrivals.length, state.mismatches.length,
      state.materialEntries.length, state.invoiceTransactions.length,
      state.financeSubmissions.length, state.counters && state.counters.poLine,
      state.counters && state.counters.grn, state.counters && state.counters.invoiceGrn
    ].join(':');
    if (appDataCache && appDataCache.key === cacheKey) return clone(appDataCache.value);
    var lines = derive();
    var refs = cachedReferenceData(state, lines);
    var result = {
      spreadsheetUrl: srmSpreadsheetUrl_(),
      pos: clone(lines),
      arrivals: clone(state.arrivals),
      materialEntries: materialEntriesWithLinkStatus(state.materialEntries),
      mismatches: clone(state.mismatches),
      invoiceTransactions: effectiveInvoices(),
      finance: clone(state.financeSubmissions),
      vendors: refs.vendors,
      products: refs.products,
      openPoSummary: refs.openPoSummary,
      invalidNumericCount: 0,
      invalidNumeric: []
    };
    appDataCache = { key: cacheKey, value: clone(result) };
    return result;
  }

  function financeRecords(po) {
    var state = readStore();
    var byInvoice = financeByInvoiceId();
    var grouped = {};
    var roundOffByInvoice = {};
    effectiveInvoices().forEach(function (invoice) {
      if (po && String(invoice.po || '').toLowerCase() !== String(po).toLowerCase()) return;
      if (!invoice.invoiceId) return;
      var record = grouped[invoice.invoiceId] || (grouped[invoice.invoiceId] = {
        invoiceId: invoice.invoiceId, grnNo: invoice.grnNo || '', po: invoice.po,
        invNo: invoice.invNo, invDate: invoice.invDate, vendor: invoice.vendor,
        sentStatus: 'Pending', sentDate: '', items: [], totalAmount: 0
      });
      var finance = byInvoice[String(invoice.invoiceId).trim()];
      record.sentStatus = finance && String(finance.sentStatus).trim() === 'Sent' ? 'Sent' : 'Pending';
      record.sentDate = record.sentStatus === 'Sent' && finance ? finance.sentDate : '';
      record.items.push({ product: invoice.product, quantity: invoice.invQty, rate: invoice.invRate, total: invoice.invTotal });
      record.totalAmount = r2(record.totalAmount + num(invoice.invTotal));
      var roundOff = num(invoice.invRoundOff);
      if (Math.abs(roundOff) > 0 && roundOffByInvoice[invoice.invoiceId] === undefined) roundOffByInvoice[invoice.invoiceId] = roundOff;
    });
    return Object.keys(grouped).map(function (id) {
      grouped[id].totalAmount = r2(num(grouped[id].totalAmount) + (roundOffByInvoice[id] || 0));
      return grouped[id];
    });
  }

  function materialLinkStatus(entry) {
    var po = text(entry && entry.po);
    return po && po !== '-' ? 'Linked' : 'Awaiting PO';
  }

  function materialEntriesWithLinkStatus(entries) {
    var state = readStore();
    var allEntries = state.materialEntries;
    var allArrivals = state.arrivals;
    return (Array.isArray(entries) ? entries : []).map(function (entry) {
      var copy = clone(entry);
      // Legacy values stay server-side; the active UI uses Entry ID only.
      delete copy.trackingId;
      copy.status = materialLinkStatus(entry);
      var type = normalizeType(entry && entry.confirmationType);
      var po = text(entry && entry.po).toLowerCase();
      var dcNo = text(entry && (entry.dcNo || entry.processedDcNo)).toLowerCase();
      var linkedInvoice = (type === 'DC' && !!po && !!dcNo && allEntries.some(function (candidate) {
        return normalizeType(candidate && candidate.confirmationType) === 'INVOICE' &&
          text(candidate && candidate.po).toLowerCase() === po &&
          text(candidate && (candidate.dcNo || candidate.sourceDcNo)).toLowerCase() === dcNo &&
          (!text(entry.lineId) || !text(candidate.lineId) || String(candidate.lineId) === String(entry.lineId));
      })) || (type === 'DC' && !!po && !!dcNo && allArrivals.some(function (arrival) {
        return text(arrival && (arrival.linkedPo || arrival.po)).toLowerCase() === po &&
          text(arrival && (arrival.dcNo || arrival.processedDcNo)).toLowerCase() === dcNo &&
          (!text(entry.lineId) || !text(arrival.linkedLineId) || String(arrival.linkedLineId) === String(entry.lineId)) &&
          !!text(arrival && (arrival.invoiceId || arrival.invoicedInvNo));
      }));
      if (type === 'INVOICE') {
        copy.chainPath = po ? 'PO → Invoice' : 'Invoice (awaiting PO/link)';
      } else if (po && (text(entry && entry.invNo) || text(entry && entry.appliedInvoiceId) || linkedInvoice)) {
        copy.chainPath = 'DC → PO → Invoice';
      } else if (po) {
        copy.chainPath = 'DC → PO';
      } else if (text(entry && (entry.dcNo || entry.processedDcNo))) {
        copy.chainPath = 'DC (awaiting PO/link)';
      } else {
        copy.chainPath = 'DC → PO';
      }
      copy.chain = copy.chainPath;
      return copy;
    });
  }

  function materialResponse(entries) {
    var all = materialEntriesWithLinkStatus(readStore().materialEntries);
    var created = Array.isArray(entries) ? entries : [entries];
    var first = created[0] || {};
    return {
      ok: true,
      entryId: first.entryId || '',
      grnNo: first.grnNo || '',
      entry: materialEntriesWithLinkStatus([first])[0],
      entryIds: created.map(function (entry) { return entry.entryId; }),
      entries: materialEntriesWithLinkStatus(created),
      materialEntries: all,
      data: { materialEntries: all }
    };
  }

  function sameProductPack(aProduct, aPack, bProduct, bPack) {
    if (text(aProduct).toLowerCase() !== text(bProduct).toLowerCase()) return false;
    var left = text(aPack).toLowerCase();
    var right = text(bPack).toLowerCase();
    return !left || !right || left === right;
  }

  function normalizeType(value) {
    return text(value).toUpperCase() === 'INVOICE' ? 'INVOICE' : 'DC';
  }

  function sameMaterialGroup(entry, anchor) {
    if (text(entry.vendor).toLowerCase() !== text(anchor.vendor).toLowerCase()) return false;
    if (normalizeType(anchor.confirmationType) === 'INVOICE') {
      return text(entry.invNo).toLowerCase() === text(anchor.invNo).toLowerCase() && String(entry.invDate || '') === String(anchor.invDate || '');
    }
    if (text(anchor.dcNo)) {
      return text(entry.dcNo).toLowerCase() === text(anchor.dcNo).toLowerCase() && String(entry.dcDate || '') === String(anchor.dcDate || '');
    }
    return text(entry.invNo).toLowerCase() === text(anchor.invNo).toLowerCase() && String(entry.invDate || '') === String(anchor.invDate || '');
  }

  function materialDocumentKeys(entry) {
    var vendor = text(entry.vendor).toLowerCase();
    var product = text(entry.product).toLowerCase();
    var dcNo = text(entry.dcNo).toLowerCase();
    var invNo = text(entry.invNo).toLowerCase();
    var po = text(entry.po).toLowerCase();
    var type = normalizeType(entry.confirmationType);
    var keys = [];
    if (type === 'DC' && vendor && product && dcNo) {
      keys.push(vendor + '|DC|' + dcNo + '|' + product);
      if (po) keys.push(vendor + '|DC|' + dcNo + '|' + po + '|' + product);
    }
    if (type === 'INVOICE' && vendor && product && invNo) {
      keys.push(vendor + '|INV|' + invNo + '|' + product);
      if (po) keys.push(vendor + '|INV|' + invNo + '|' + po + '|' + product);
    }
    return keys;
  }

  function duplicateMaterial(entry, excludeId) {
    var keys = materialDocumentKeys(entry);
    if (!keys.length) return null;
    return readStore().materialEntries.filter(function (existing) {
      if (excludeId && String(existing.entryId) === String(excludeId)) return false;
      return materialDocumentKeys(existing).some(function (key) { return keys.indexOf(key) > -1; });
    })[0] || null;
  }

  function validateMaterialPoLink(po, vendor) {
    var target = text(po);
    if (!target) return;
    var state = readStore();
    var lines = state.pos.filter(function (line) { return String(line.po || '').toLowerCase() === target.toLowerCase(); });
    if (!lines.length) throw new Error('PO ' + target + ' was not found.');
    var closed = lines.every(function (line) { return String(line.poStatus || '').toLowerCase() === 'closed'; });
    if (closed) throw new Error('PO ' + target + ' is closed and cannot be linked to a new confirmation.');
    var poVendor = text(lines[0].vendor);
    if (vendor && poVendor && text(vendor).toLowerCase() !== poVendor.toLowerCase()) {
      throw new Error('Vendor must match the linked PO vendor "' + poVendor + '".');
    }
  }

  function buildMaterialEntry(payload, existing) {
    var p = payload || {};
    var entry = existing ? clone(existing) : {
      entryId: '', confirmationType: 'DC', vendor: '', product: '', packSize: '', recQty: 0, po: '', lineId: '',
      dcNo: '', dcDate: '', invNo: '', invDate: '', invRate: '', invGst: '', invAmount: '',
      invGstAmount: '', invTotal: '', invGrandTotal: '', status: 'Received', processedOn: '', processedDcNo: '',
      appliedInvoiceId: '', createdOn: stamp(), updatedOn: '', taxType: '', roundOff: '', trackingId: ''
    };
    entry.confirmationType = normalizeType(p.confirmationType || entry.confirmationType);
    entry.vendor = text(p.vendor);
    entry.product = text(p.product);
    if (Object.prototype.hasOwnProperty.call(p, 'packSize')) entry.packSize = text(p.packSize);
    entry.recQty = r4(num(p.recQty));
    entry.po = text(p.po);
    entry.lineId = text(p.lineId);
    entry.dcNo = text(p.dcNo);
    entry.dcDate = isoDate(p.dcDate);
    entry.invNo = text(p.invNo);
    entry.invDate = isoDate(p.invDate);
    ['invRate', 'invGst', 'invAmount', 'invGstAmount', 'invTotal', 'invGrandTotal', 'roundOff'].forEach(function (key) {
      entry[key] = p[key] === '' || p[key] === null || p[key] === undefined ? '' : r2(num(p[key]));
    });
    entry.taxType = String(p.taxType === null || p.taxType === undefined ? '' : p.taxType).trim();
    entry.status = materialLinkStatus(entry);
    entry.updatedOn = stamp();
    return entry;
  }

  function validateMaterialDocument(entry) {
    if (!entry.vendor) throw new Error('Vendor is required.');
    if ((entry.dcNo && !entry.dcDate) || (!entry.dcNo && entry.dcDate)) throw new Error('Enter both DC No. and DC Date, or leave both blank.');
    if ((entry.invNo && !entry.invDate) || (!entry.invNo && entry.invDate)) throw new Error('Enter both Invoice No. and Invoice Date, or leave both blank.');
    if (entry.confirmationType === 'INVOICE') {
      if (!entry.invNo || !entry.invDate) throw new Error('Invoice No. and Invoice Date are required for an invoice confirmation.');
    } else if (!entry.dcNo && !entry.invNo) {
      throw new Error('Enter a DC No. and DC Date or an Invoice No. and Invoice Date.');
    }
    if (entry.dcDate && !validIso(entry.dcDate)) throw new Error('DC Date must be a valid date.');
    if (entry.invDate && !validIso(entry.invDate)) throw new Error('Invoice Date must be a valid date.');
  }

  function validateMaterialLine(payload, entry, index) {
    var prefix = index ? 'Line ' + index + ': ' : '';
    if (!entry.product) throw new Error(prefix + 'Product is required.');
    if (!(entry.recQty > 0)) throw new Error(prefix + 'Received Qty must be greater than zero.');
  }

  function assertReceiptWithinPo(line, quantity) {
    var state = readStore();
    var received = 0;
    state.arrivals.forEach(function (arrival) {
      if (arrival.linkedLineId === line.lineId && arrival.receiptStatus === 'Applied') received += num(arrival.recQty);
    });
    received = openingRecQty(line, received) + received;
    if (received + num(quantity) > num(line.poQty) + EPS) {
      throw new Error('Received quantity exceeds the remaining PO quantity for ' + line.product + '.');
    }
  }

  function assertInvoiceWithinPo(line, quantity, reservedQuantity) {
    var already = 0;
    readStore().invoiceTransactions.forEach(function (invoice) {
      if (invoice.lineId === line.lineId) already += num(invoice.invQty);
    });
    var available = r4(Math.max(num(line.poQty) - already - num(reservedQuantity), 0));
    if (num(quantity) > available + EPS) {
      throw new Error('Invoice Qty cannot exceed PO balance ' + available + ' for S.No ' + (num(line.lineNo) || ''));
    }
  }

  function pendingInvoiceConfirmationQty(state, po, lineId, excludedIds) {
    return state.materialEntries.reduce(function (total, entry) {
      if (normalizeType(entry.confirmationType) !== 'INVOICE' ||
          String(entry.po || '').toLowerCase() !== String(po || '').toLowerCase() ||
          String(entry.lineId || '') !== String(lineId || '') ||
          entry.processedOn || entry.appliedInvoiceId ||
          (excludedIds || []).indexOf(String(entry.entryId)) > -1) return total;
      return total + num(entry.recQty);
    }, 0);
  }

  function nextGrnCounter_(counter, isDc) {
    var next = Math.max(4999, num(counter)) + 1;
    if (next % 2 !== (isDc ? 0 : 1)) next++;
    return next;
  }

  function grnNoForDc(date) {
    if (!validIso(date)) throw new Error('A valid entry date is required to generate the GRN number.');
    var next = nextGrnCounter_(readStore().counters.dcGrn, true);
    return 'GRN' + String(date).slice(8, 10) + String(date).slice(5, 7) + String(date).slice(2, 4) + '-' + next;
  }

  function grnNoForInvoice(date) {
    if (!validIso(date)) throw new Error('A valid entry date is required to generate the GRN number.');
    var next = nextGrnCounter_(readStore().counters.invoiceGrn, false);
    return 'GRN' + String(date).slice(8, 10) + String(date).slice(5, 7) + String(date).slice(2, 4) + '-' + next;
  }

  function grnNoForCounter(date, counter) {
    if (!validIso(date)) throw new Error('A valid entry date is required to generate the GRN number.');
    return 'GRN' + String(date).slice(8, 10) + String(date).slice(5, 7) + String(date).slice(2, 4) + '-' + counter;
  }

  function commitGrnNoDc(grnNo) {
    var value = Number(String(grnNo || '').split('-').pop());
    if (Number.isFinite(value)) readStore().counters.dcGrn = Math.max(num(readStore().counters.dcGrn), value);
  }

  function commitGrnNoInvoice(grnNo) {
    var value = Number(String(grnNo || '').split('-').pop());
    if (Number.isFinite(value)) readStore().counters.invoiceGrn = Math.max(num(readStore().counters.invoiceGrn), value);
  }

  function invoiceLineGrnDc(state, lineId, materialEntries) {
    var id = text(lineId);
    var entries = Array.isArray(materialEntries) && materialEntries.length ? materialEntries : (state.materialEntries || []);
    var entry = null;
    var invoiceEntry = null;
    entries.forEach(function (candidate) {
      if (text(candidate.lineId) !== id) return;
      if (!entry) entry = candidate;
      if (!invoiceEntry && normalizeType(candidate.confirmationType) === 'INVOICE' && !candidate.processedOn && !candidate.appliedInvoiceId) invoiceEntry = candidate;
    });
    if (invoiceEntry) entry = invoiceEntry;
    var dcNo = text(entry && (entry.dcNo || entry.sourceDcNo));
    var arrivals = (state.arrivals || []).filter(function (arrival) {
      return text(arrival.linkedLineId) === id && text(arrival.receiptStatus) !== 'Void';
    });
    if (dcNo) {
      var matched = arrivals.filter(function (arrival) { return dcKey(arrival.dcNo) === dcKey(dcNo); });
      if (matched.length) arrivals = matched;
    }
    arrivals.sort(function (a, b) {
      return String(a.appliedOn || a.dcDate || '').localeCompare(String(b.appliedOn || b.dcDate || ''));
    });
    var source = arrivals[0] || {};
    return {
      grn: text((invoiceEntry && invoiceEntry.grnNo) || source.grnNo || source.grn || (entry && entry.grnNo) || ''),
      dcNo: text(source.dcNo || dcNo || (entry && entry.dcNo) || '')
    };
  }

  function nextGrnNoDc(date) {
    var grnNo = grnNoForDc(date);
    commitGrnNoDc(grnNo);
    commit();
    return grnNo;
  }

  function poLines(po) {
    var target = String(po || '').trim().toLowerCase();
    return readStore().pos.filter(function (line) { return String(line.po || '').toLowerCase() === target && !isRoundOff(line.product); });
  }

  function assertPoOpen(po) {
    var lines = poLines(po);
    if (!lines.length) throw new Error('PO ' + po + ' was not found.');
    if (lines.every(function (line) { return String(line.poStatus || '').toLowerCase() === 'closed'; })) {
      throw new Error('PO ' + po + ' is closed and view-only.');
    }
  }

  function apiGetAppData() {
    return timed_('TOTAL getAppData', function () { return appData(); });
  }

  function apiSavePo(payload) {
    var state = readStore();
    payload = payload || {};
    var gmailEntryId = text(payload.entryId);
    var gmailEntries = [];
    var gmailAnchor = null;
    if (gmailEntryId) {
      gmailAnchor = state.materialEntries.filter(function (entry) {
        return text(entry.entryId).toUpperCase() === gmailEntryId.toUpperCase();
      })[0];
      if (!gmailAnchor) throw new Error('No confirmation found for Entry ID ' + gmailEntryId + '.');
      if (text(gmailAnchor.po)) throw new Error('Confirmation ' + gmailEntryId + ' is already linked to PO ' + gmailAnchor.po + '.');
      gmailEntries = state.materialEntries.filter(function (entry) {
        return normalizeType(entry.confirmationType) === normalizeType(gmailAnchor.confirmationType) && sameMaterialGroup(entry, gmailAnchor);
      });
      if (gmailEntries.some(function (entry) { return text(entry.po); })) {
        var linkedEntry = gmailEntries.filter(function (entry) { return text(entry.po); })[0];
        throw new Error('Confirmation ' + gmailEntryId + ' is already linked to PO ' + linkedEntry.po + '.');
      }
      if (gmailEntries.some(function (entry) { return entry.processedOn || entry.appliedInvoiceId; })) {
        throw new Error('Confirmation ' + gmailEntryId + ' has already been processed.');
      }
    }
    var header = payload.po || {};
    var dept = text(header.dept);
    var po = text(header.po);
    var vendor = text(header.vendor);
    var poDate = isoDate(header.poDate);
    var linesPayload = Array.isArray(payload.lines) ? payload.lines : [];
    var isEdit = !!(payload && payload.isEdit);
    var originalPo = text((payload && payload.originalPo) || po);
    var poRoundOff = poMoneyInput(header.roundOff, 'Round Off');
    var poAmount = poMoneyInput(header.amount, 'Amount');
    var poTaxableAmount = poMoneyInput(header.taxableAmount, 'Taxable Amount');
    var poDiscount = poMoneyInput(header.discount, 'Discount');
    var taxType = text(header.taxType);
    var requestedGst = poMoneyInput(header.gstAmount, 'GST Amount');
    var gstMode = normalizeGstMode(header.gstMode);

    if (!po) throw new Error('PO Number is required.');
    if (poAmount < 0) throw new Error('Amount cannot be negative.');
    if (poTaxableAmount < 0) throw new Error('Taxable Amount cannot be negative.');
    if (poDiscount < 0) throw new Error('Discount cannot be negative.');
    if (requestedGst < 0) throw new Error('GST Amount cannot be negative.');
    if (taxType !== 'Intra-State' && taxType !== 'Inter-State') throw new Error('Select a PO tax type.');
    poRoundOff = poRoundMoney(poRoundOff);
    poAmount = poRoundMoney(poAmount);
    poTaxableAmount = poRoundMoney(poTaxableAmount);
    poDiscount = poRoundMoney(poDiscount);
    if (poDate && !validIso(poDate)) throw new Error('PO Date must be a valid date.');
    if (!isEdit && !poDate) throw new Error('PO Date is required.');
    if (!isEdit && !linesPayload.length) throw new Error('At least one product line is required.');
    if (isEdit) assertPoOpen(originalPo);
    else if (poLines(po).length) throw new Error('PO ' + po + ' already exists.');
    if (isEdit && originalPo.toLowerCase() !== po.toLowerCase() && poLines(po).length) {
      throw new Error('PO ' + po + ' already exists.');
    }
    if (!dept || !vendor) throw new Error('Department and Vendor are required.');
    if (gmailAnchor && text(gmailAnchor.vendor).toLowerCase() !== vendor.toLowerCase()) {
      throw new Error('Vendor must match the confirmation vendor "' + text(gmailAnchor.vendor) + '".');
    }

    var byLineId = {};
    state.pos.forEach(function (line) { if (line.lineId) byLineId[line.lineId] = line; });
    var seenKeys = {};
    linesPayload.forEach(function (item, index) {
      var product = text(item.product);
      var packSize = text(item.packSize);
      var lineQty = numberOrZero(item.poQty, 'Qty');
      numberOrZero(item.poRate, 'Rate');
      numberOrZero(item.poGst, 'GST %');
      var key = product.toLowerCase() + '|' + packSize.toLowerCase();
      if (!product) throw new Error('Product Name is required on line ' + (index + 1) + '.');
      if (isRoundOff(product)) throw new Error('Round Off is not a product.');
      if (!(lineQty > 0)) throw new Error('Qty must be greater than zero on line ' + (index + 1) + '.');
      if (numberOrZero(item.poRate, 'Rate') < 0 || numberOrZero(item.poGst, 'GST %') < 0) throw new Error('Rate and GST cannot be negative on line ' + (index + 1) + '.');
      if (seenKeys[key]) throw new Error('Product "' + product + '" with the same pack size appears more than once.');
      seenKeys[key] = true;
      if (item.lineId && (!byLineId[item.lineId] || String(byLineId[item.lineId].po).toLowerCase() !== originalPo.toLowerCase())) {
        throw new Error('PO line ' + item.lineId + ' was not found. Refresh and try again.');
      }
      if (item.lineId) {
        var current = byLineId[item.lineId];
        var received = num(current.recQty) + state.arrivals.filter(function (arrival) {
          return arrival.linkedLineId === current.lineId && arrival.receiptStatus === 'Applied';
        }).reduce(function (total, arrival) { return total + num(arrival.recQty); }, 0);
        if (lineQty + EPS < received) throw new Error('PO quantity cannot be reduced below the received quantity for ' + product + '.');
      }
    });
    var poMoney = calculatePoMoney(linesPayload, taxType, poAmount, poTaxableAmount, requestedGst, poDiscount, poRoundOff, gstMode);
    if (poMoney.discount > poMoney.amount + EPS) throw new Error('Discount cannot exceed Amount.');
    gmailEntries.forEach(function (entry) {
      var item = linesPayload.filter(function (line) {
        return sameProductPack(entry.product, entry.packSize, line.product, line.packSize);
      })[0];
      if (!item) throw new Error('PO Entry is missing confirmation product "' + text(entry.product) + '".');
      if (num(item.poQty) + EPS < num(entry.recQty)) {
        throw new Error('PO Qty cannot be less than confirmation Qty for ' + text(entry.product) + '.');
      }
      if (normalizeType(gmailAnchor.confirmationType) === 'DC') {
        if (!text(entry.grnNo)) throw new Error('Confirmation ' + gmailEntryId + ' has no GRN.');
        if (!text(entry.dcNo) || !validIso(isoDate(entry.dcDate))) {
          throw new Error('Confirmation ' + gmailEntryId + ' must have a valid DC No. and DC Date.');
        }
      } else if (!text(entry.grnNo)) {
        throw new Error('Confirmation ' + gmailEntryId + ' has no GRN.');
      }
    });

    var originalLines = state.pos.filter(function (line) { return String(line.po || '').toLowerCase() === originalPo.toLowerCase() && !isRoundOff(line.product); });
    if (isEdit && originalLines.some(function (line) { return !seenKeys[text(line.product).toLowerCase() + '|' + text(line.packSize).toLowerCase()]; })) {
      throw new Error('Existing PO lines cannot be deleted.');
    }
    var previousPoHeader = originalLines[0] || null;
    var previousManualGst = !!(previousPoHeader && (previousPoHeader.poGstManual === true || String(previousPoHeader.poGstManual).toUpperCase() === 'TRUE'));
    var previousGstAmount = previousPoHeader && previousPoHeader.poSummaryGstAmount !== null &&
      previousPoHeader.poSummaryGstAmount !== undefined && previousPoHeader.poSummaryGstAmount !== ''
      ? poRoundMoney(previousPoHeader.poSummaryGstAmount)
      : poRoundMoney(originalLines.reduce(function (sum, line) { return sum + num(line.poGstAmount); }, 0));
    var poGstAudit = null;
    if (!previousManualGst ||
        Math.abs(previousGstAmount - poMoney.gstAmount) >= 0.005 ||
        text(previousPoHeader && previousPoHeader.poTaxType) !== taxType) {
      poGstAudit = {
        timestamp: stamp(),
        po: po,
        action: previousManualGst ? 'MANUAL_GST_UPDATED' : 'MANUAL_GST_ENTRY',
        automaticGstAmount: 0,
        previousGstAmount: previousGstAmount,
        newGstAmount: poMoney.gstAmount,
        taxType: taxType,
        cgst: poMoney.cgst,
        sgst: poMoney.sgst,
        igst: poMoney.igst,
        discount: poMoney.discount,
        roundOff: poMoney.roundOff,
        totalAmount: poMoney.total,
        reason: 'PO summary GST amount entered manually.'
      };
    }

    var linkedArrivalIds = {};
    linesPayload.forEach(function (item) {
      if (!item.arrivalId) return;
      var id = String(item.arrivalId);
      if (linkedArrivalIds[id]) throw new Error('An arrival can only be linked once.');
      linkedArrivalIds[id] = true;
      var arrival = state.arrivals.filter(function (candidate) { return String(candidate.id) === id; })[0];
      if (!arrival) throw new Error('Arrival ' + id + ' was not found.');
      if (arrival.receiptStatus === 'Applied' || arrival.receiptStatus === 'Void') {
        throw new Error('Arrival ' + arrival.id + ' is already ' + arrival.receiptStatus.toLowerCase() + '.');
      }
    });

    var saved = [];
    var arrivalLinks = [];
    var maxLine = state.counters.poLine || 0;
    var maxLineNo = state.pos.reduce(function (max, line) {
      return String(line.po || '').toLowerCase() === po.toLowerCase() ? Math.max(max, num(line.lineNo)) : max;
    }, 0);
    linesPayload.forEach(function (item, index) {
      var base = item.lineId && byLineId[item.lineId] ? byLineId[item.lineId] : null;
      if (!base) {
        base = blankLine();
        base.sl = state.pos.length + 1;
        base.lineId = 'PL-' + pad(++maxLine, 6);
        base.openingRecQty = '';
        state.pos.push(base);
      }
      base.po = po;
      base.dept = dept;
      base.poDate = poDate;
      base.vendor = vendor;
      base.lineNo = index + 1;
      base.product = text(item.product);
      base.packSize = text(item.packSize);
      base.category = text(item.category || base.category);
      base.poQty = num(item.poQty);
      base.poRate = num(item.poRate);
      base.poGst = num(item.poGst);
      base.poRoundOff = poRoundOff;
      base.poDiscount = index === 0 ? poMoney.discount : 0;
      base.poLineDiscount = poMoney.lines[index].discount;
      base.poTaxableAmount = poMoney.lines[index].taxable;
      base.poGstMode = 'exclusive';
      base.poTaxType = taxType;
      base.poAutoGstAmount = 0;
      base.poAmount = poMoney.lines[index].amount;
      base.poGstAmount = poMoney.lines[index].gst;
      base.poCgst = poMoney.lines[index].cgst;
      base.poSgst = poMoney.lines[index].sgst;
      base.poIgst = poMoney.lines[index].igst;
      base.poTotal = poMoney.lines[index].total;
      base.poGstManual = index === 0;
      base.poGrandTotal = index === 0 ? poMoney.total : 0;
      base.poSummaryAmount = index === 0 ? poMoney.amount : null;
      base.poSummaryTaxableAmount = index === 0 ? poMoney.taxableAmount : null;
      base.poSummaryGstAmount = index === 0 ? poMoney.gstAmount : null;
      base.poSummaryCgst = index === 0 ? poMoney.cgst : null;
      base.poSummarySgst = index === 0 ? poMoney.sgst : null;
      base.poSummaryIgst = index === 0 ? poMoney.igst : null;
      base.poSummaryGstMode = index === 0 ? poMoney.gstMode : '';
      base.poSummaryTotal = index === 0 ? poMoney.total : null;
      base.poValue = base.poTotal;
      saved.push(base);
      if (item.arrivalId) arrivalLinks.push({ line: base, id: item.arrivalId });
    });

    state.counters.poLine = maxLine;
    arrivalLinks.forEach(function (link) {
      var arrival = state.arrivals.filter(function (item) { return String(item.id) === String(link.id); })[0];
      if (!arrival) throw new Error('Arrival ' + link.id + ' was not found.');
      if (arrival.receiptStatus === 'Applied' || arrival.receiptStatus === 'Void') throw new Error('Arrival ' + arrival.id + ' is already ' + arrival.receiptStatus.toLowerCase() + '.');
      arrival.linkedPo = po;
      arrival.linkedLineId = link.line.lineId;
      arrival.linkMode = 'Create PO';
      arrival.linkedOn = stamp();
      arrival.appliedOn = stamp();
      arrival.receiptStatus = 'Applied';
      link.line.dcNo = link.line.dcNo || arrival.dcNo || '';
      link.line.dcDate = link.line.dcDate || arrival.dcDate || '';
    });

    if (isEdit && originalPo.toLowerCase() !== po.toLowerCase()) {
      var ids = {};
      saved.forEach(function (line) { ids[line.lineId] = true; });
      state.arrivals.forEach(function (arrival) {
        if (ids[arrival.linkedLineId] || String(arrival.linkedPo || '').toLowerCase() === originalPo.toLowerCase()) arrival.linkedPo = po;
      });
      state.invoiceTransactions.forEach(function (invoice) {
        if (ids[invoice.lineId]) invoice.po = po;
      });
      state.materialEntries.forEach(function (entry) {
        if (ids[entry.lineId] || String(entry.po || '').toLowerCase() === originalPo.toLowerCase()) entry.po = po;
      });
      state.financeSubmissions.forEach(function (finance) {
        if (String(finance.po || '').toLowerCase() === originalPo.toLowerCase()) finance.po = po;
      });
      state.mismatches.forEach(function (mismatch) {
        if (ids[mismatch.lineId] || String(mismatch.po || '').toLowerCase() === originalPo.toLowerCase()) mismatch.po = po;
      });
    }

    var linkedMaterialEntryIds = [];
    var gmailArrivals = [];
    if (gmailAnchor) {
      var arrivalIdsForGmail = state.arrivals.map(function (arrival) { return arrival.id; });
      gmailEntries.forEach(function (entry) {
        var line = saved.filter(function (candidate) {
          return sameProductPack(entry.product, entry.packSize, candidate.product, candidate.packSize);
        })[0];
        if (!line) throw new Error('PO line for confirmation product "' + text(entry.product) + '" could not be verified.');
        entry.po = po;
        entry.lineId = line.lineId;
        entry.vendor = text(entry.vendor) || vendor;
        entry.status = 'Linked';
        entry.updatedOn = stamp();
        if (normalizeType(gmailAnchor.confirmationType) === 'DC') {
          var lotNo = 'GMAIL-' + text(entry.entryId).replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 40);
          gmailArrivals.push({
            id: nextId('ARR-', arrivalIdsForGmail, 4),
            product: line.product,
            dept: line.dept,
            category: line.category,
            recQty: r4(num(entry.recQty)),
            dcNo: text(entry.dcNo),
            dcDate: isoDate(entry.dcDate),
            vendor: text(entry.vendor) || line.vendor,
            linkedPo: po,
            linkedOn: stamp(),
            createdOn: stamp(),
            linkedLineId: line.lineId,
            linkMode: 'Gmail Confirmation',
            packSize: line.packSize,
            receiptStatus: 'Applied',
            receiptSource: 'Gmail Confirmation',
            appliedOn: stamp(),
            lotNo: lotNo,
            expiryDate: '',
            stockVerified: 'No',
            verifiedOn: '',
            dcRemarks: '',
            productRemarks: '',
            grnNo: text(entry.grnNo),
            roundOff: 0,
            dcTotal: r2(num(line.poTotal)),
            grandTotal: r2(num(line.poTotal))
          });
          arrivalIdsForGmail.push(gmailArrivals[gmailArrivals.length - 1].id);
          entry.processedOn = stamp();
          entry.processedDcNo = text(entry.dcNo);
        }
        linkedMaterialEntryIds.push(entry.entryId);
      });
      if (gmailArrivals.length) state.arrivals = state.arrivals.concat(gmailArrivals);
    }

    commit();
    derive();
    return {
      ok: true,
      po: po,
      lineIds: saved.map(function (line) { return line.lineId; }),
      removedLineIds: [],
      linkedEntryId: gmailEntryId,
      linkedMaterialEntryIds: linkedMaterialEntryIds,
      poTotals: {
        amount: poMoney.amount,
        taxableAmount: poMoney.taxableAmount,
        gstAmount: poMoney.gstAmount,
        cgst: poMoney.cgst,
        sgst: poMoney.sgst,
        igst: poMoney.igst,
        discount: poMoney.discount,
        gstMode: poMoney.gstMode,
        roundOff: poMoney.roundOff,
        totalAmount: poMoney.total
      },
      _poGstAudit: poGstAudit,
      data: dataPatch()
    };
  }

  function apiSavePoWithGmailLink(payload) {
    if (!text(payload && payload.entryId)) throw new Error('Entry ID is required to create a PO from a confirmation.');
    if (payload.isEdit) throw new Error('A Gmail confirmation can only create a new PO.');
    return apiSavePo(payload);
  }

  function apiDeletePo(poNumber) {
    var state = readStore();
    var target = text(poNumber);
    if (!target) throw new Error('Choose a PO before deleting.');
    var lines = poLines(target);
    if (!lines.length) throw new Error('PO ' + target + ' was not found.');
    if (lines.every(function (line) { return String(line.poStatus || '').toLowerCase() === 'closed'; })) {
      throw new Error('PO ' + target + ' is closed and view-only.');
    }
    var targetKey = target.toLowerCase();
    var ids = {};
    lines.forEach(function (line) { ids[line.lineId] = true; });
    state.pos.forEach(function (line) {
      if (isRoundOff(line.product) && String(line.po || '').toLowerCase() === targetKey) ids[line.lineId] = true;
    });
    var invoices = state.invoiceTransactions.filter(function (invoice) {
      return ids[invoice.lineId] || String(invoice.po || '').toLowerCase() === targetKey;
    });
    var invoiceIds = {};
    var invoiceNos = {};
    var grnNos = {};
    invoices.forEach(function (invoice) {
      if (invoice.invoiceId) invoiceIds[String(invoice.invoiceId)] = true;
      if (text(invoice.invNo)) invoiceNos[text(invoice.invNo).toLowerCase()] = true;
      if (text(invoice.grnNo)) grnNos[text(invoice.grnNo).toLowerCase()] = true;
    });
    var financeRecord = state.financeSubmissions.some(function (record) {
      return String(record.po || '').toLowerCase() === targetKey ||
        invoiceIds[String(record.invoiceId)] || invoiceNos[text(record.invNo).toLowerCase()];
    });
    if (financeRecord) throw new Error('PO ' + target + ' has a Finance Submission record and cannot be deleted.');
    var linkedMaterialEntryIds = {};
    state.materialEntries.forEach(function (entry) {
      if (ids[entry.lineId] || String(entry.po || '').toLowerCase() === targetKey || invoiceIds[String(entry.appliedInvoiceId)]) {
        linkedMaterialEntryIds[String(entry.entryId)] = true;
      }
    });
    var dcKeys = {};
    var removedArrivalIds = [];
    state.arrivals = state.arrivals.filter(function (arrival) {
      var direct = String(arrival.linkedPo || '').toLowerCase() === targetKey || ids[arrival.linkedLineId] || invoiceIds[String(arrival.invoiceId)];
      var unlinked = !text(arrival.linkedPo) && !text(arrival.linkedLineId);
      var remove = direct || (unlinked && (
        invoiceNos[text(arrival.invoicedInvNo).toLowerCase()] || grnNos[text(arrival.grnNo).toLowerCase()] || dcKeys[dcKey(arrival.dcNo)]
      ));
      if (remove) removedArrivalIds.push(arrival.id);
      return !remove;
    });
    state.invoiceTransactions = state.invoiceTransactions.filter(function (invoice) {
      return !ids[invoice.lineId] && !invoiceIds[String(invoice.invoiceId)] && String(invoice.po || '').toLowerCase() !== targetKey;
    });
    state.financeSubmissions = state.financeSubmissions.filter(function (record) {
      return !invoiceIds[String(record.invoiceId)] && !invoiceNos[text(record.invNo).toLowerCase()] && String(record.po || '').toLowerCase() !== targetKey;
    });
    var removedMismatchIds = [];
    state.mismatches = state.mismatches.filter(function (mismatch) {
      var remove = ids[mismatch.lineId] || String(mismatch.po || '').toLowerCase() === targetKey || invoiceNos[text(mismatch.invNo).toLowerCase()];
      if (remove) removedMismatchIds.push(mismatch.id);
      return !remove;
    });
    var removedMaterialEntryIds = [];
    state.materialEntries = state.materialEntries.filter(function (entry) {
      if (linkedMaterialEntryIds[String(entry.entryId)]) {
        entry.po = '';
        entry.lineId = '';
        entry.status = 'Awaiting PO';
        entry.processedOn = '';
        entry.processedDcNo = '';
        entry.appliedInvoiceId = '';
        entry.updatedOn = stamp();
        return true;
      }
      var direct = ids[entry.lineId] || String(entry.po || '').toLowerCase() === targetKey || invoiceIds[String(entry.appliedInvoiceId)];
      var unlinked = !text(entry.po) && !text(entry.lineId);
      var remove = direct || (unlinked && invoiceNos[text(entry.invNo).toLowerCase()]);
      if (remove) removedMaterialEntryIds.push(entry.entryId);
      return !remove;
    });
    var removedLineIds = Object.keys(ids);
    state.pos = state.pos.filter(function (line) { return !ids[line.lineId]; });
    commit();
    derive();
    return {
      ok: true,
      po: target,
      removedLineIds: removedLineIds,
      removedArrivalIds: removedArrivalIds,
      removedInvoiceIds: Object.keys(invoiceIds),
      removedMaterialEntryIds: removedMaterialEntryIds,
      removedMismatchIds: removedMismatchIds,
      data: dataPatch()
    };
  }

  function apiVerifyStock(arrivalId) {
    var state = readStore();
    var arrival = state.arrivals.filter(function (item) { return String(item.id) === String(arrivalId); })[0];
    if (!arrival) throw new Error('Receipt ' + arrivalId + ' was not found.');
    if (arrival.receiptStatus !== 'Applied') throw new Error('Only applied receipts can be verified.');
    arrival.stockVerified = 'Yes';
    arrival.verifiedOn = stamp();
    commit();
    derive();
    return { ok: true, id: arrival.id, arrivals: clone(state.arrivals), data: dataPatch() };
  }

  function apiSaveDcEntries(payload) {
    var state = readStore();
    var items = Array.isArray(payload.items) ? payload.items : (Array.isArray(payload) ? payload : []);
    var common = payload && !Array.isArray(payload) ? payload : {};
    var dcNo = text(common.dcNo);
    var dcDate = isoDate(common.dcDate);
    var roundOff = r2(numberOrZero(common.roundOff, 'Round Off'));
    if (!items.length) throw new Error('No DC rows were supplied.');
    if (!dcNo) throw new Error('DC Number is required.');
    if (!validIso(dcDate)) throw new Error('DC Date must be a valid date.');

    var byLineId = {};
    var byExtraId = {};
    state.pos.forEach(function (line) {
      if (line.lineId) byLineId[line.lineId] = line;
      if (line.extraId) byExtraId[String(line.extraId)] = line;
    });
    var anchorLine = state.pos.filter(function (line) { return String(line.po || '').toLowerCase() === text(common.po).toLowerCase(); })[0] || state.pos[0] || {};
    var targetPo = text(common.po) || text(anchorLine.po);
    var receivedByLine = {};
    state.arrivals.forEach(function (arrival) {
      if (arrival.linkedLineId && arrival.receiptStatus === 'Applied') {
        receivedByLine[arrival.linkedLineId] = (receivedByLine[arrival.linkedLineId] || 0) + num(arrival.recQty);
      }
    });
    Object.keys(byLineId).forEach(function (lineId) {
      receivedByLine[lineId] = receivedByLine[lineId] || 0;
      if (receivedByLine[lineId] > EPS) receivedByLine[lineId] = openingRecQty(byLineId[lineId], receivedByLine[lineId]);
    });
    var dcKeys = {};
    state.arrivals.forEach(function (arrival) {
      var line = byLineId[arrival.linkedLineId];
      var key = [arrival.dcNo, arrival.lotNo, arrival.product, line ? line.po : arrival.linkedPo].map(function (value) { return text(value).toLowerCase(); }).join('|');
      dcKeys[key] = true;
    });

    var created = [];
    var seenLines = {};
    var arrivalIds = state.arrivals.map(function (item) { return item.id; });
    items.forEach(function (item) {
      var extraId = text(item.lineId);
      var line = byLineId[extraId];
      var isExtra = !line && extraId.indexOf('EXTRA-') === 0;
      var qty = numberOrZero(item.recQty, 'DC Received Qty');
      if (!(qty > 0)) throw new Error('DC Received Qty must be greater than zero.');
      if (isExtra) {
        if (!targetPo) throw new Error('Choose a PO before adding an extra product.');
        var extraProduct = text(item.product);
        if (!extraProduct) throw new Error('Product name is required for each added row.');
        var extraRate = numberOrZero(item.rate, 'Rate');
        var extraGst = numberOrZero(item.gst, 'GST %');
        if (extraRate < 0 || extraGst < 0) throw new Error('Rate and GST cannot be negative.');
        line = byExtraId[extraId];
        if (!line) {
          var lineIds = state.pos.map(function (existing) { return existing.lineId; });
          line = {
            lineId: nextId('LN-', lineIds, 4), po: targetPo, vendor: text(anchorLine.vendor),
            dept: text(anchorLine.dept), category: text(anchorLine.category), poDate: text(anchorLine.poDate),
            product: extraProduct, packSize: text(item.packSize), poQty: 0,
            poRate: extraRate, poGst: extraGst, poGstMode: normalizeGstMode(item.poGstMode || common.gstMode), poAmount: 0, poGstAmount: 0,
            poTotal: 0, extraId: extraId, createdOn: stamp()
          };
          state.pos.push(line);
          byLineId[line.lineId] = line;
          byExtraId[extraId] = line;
          lineIds.push(line.lineId);
          receivedByLine[line.lineId] = 0;
        } else {
          line.product = extraProduct;
          line.packSize = text(item.packSize);
          line.poRate = extraRate;
          line.poGst = extraGst;
          line.poGstMode = normalizeGstMode(item.poGstMode || common.gstMode);
        }
        line.poQty = r4(num(line.poQty) + qty);
        var extraGross = r2(num(line.poRate) * num(line.poQty));
        line.poAmount = normalizeGstMode(line.poGstMode) === 'inclusive' ? r2(extraGross / (1 + num(line.poGst) / 100)) : extraGross;
        line.poGstAmount = normalizeGstMode(line.poGstMode) === 'inclusive'
          ? r2(extraGross - line.poAmount)
          : r2(num(line.poAmount) * num(line.poGst) / 100);
        line.poTotal = r2(num(line.poAmount) + num(line.poGstAmount));
      }
      if (!line) throw new Error('PO line not found.');
      assertPoOpen(line.po);
      var lotNo = text(item.lotNo) || 'AUTO-' + dcNo.replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 40) + '-' + String(line.lineId).replace(/[^a-zA-Z0-9_-]/g, '');
      var key = [dcNo, lotNo, line.product, line.po].map(function (value) { return text(value).toLowerCase(); }).join('|');
      if (dcKeys[key]) throw new Error('DC ' + dcNo + ' with lot ' + lotNo + ' is already recorded for ' + line.product + '.');
      dcKeys[key] = true;
      var projected = (receivedByLine[line.lineId] || 0) + (seenLines[line.lineId] || 0) + qty;
      if (projected > num(line.poQty) + EPS) throw new Error('DC quantity exceeds the remaining PO quantity for ' + line.product + '.');
      seenLines[line.lineId] = (seenLines[line.lineId] || 0) + qty;
      var thisDcTotal = isExtra
        ? (normalizeGstMode(line.poGstMode) === 'inclusive'
          ? r2(num(line.poRate) * qty)
          : r2(num(line.poRate) * qty + r2(num(line.poRate) * qty * num(line.poGst) / 100)))
        : r2(num(line.poTotal));
      var arrival = {
        id: nextId('ARR-', arrivalIds, 4),
        product: line.product, dept: line.dept, category: line.category, recQty: r4(qty),
        dcNo: dcNo, dcDate: dcDate, vendor: line.vendor, linkedPo: line.po,
        linkedOn: stamp(), createdOn: stamp(), linkedLineId: line.lineId, linkMode: isExtra ? 'DC Extra Row' : 'DC Entry',
        packSize: line.packSize, receiptStatus: 'Applied', receiptSource: 'DC Entry',
        appliedOn: stamp(), lotNo: lotNo, expiryDate: isoDate(item.expiryDate), stockVerified: 'No',
        verifiedOn: '', dcRemarks: text(common.remarks), productRemarks: text(item.itemRemarks || item.remarks), grnNo: '',
        roundOff: roundOff, dcTotal: thisDcTotal, grandTotal: r2(thisDcTotal + roundOff)
      };
      created.push(arrival);
      arrivalIds.push(arrival.id);
    });

    var materialIds = Array.isArray(common.materialEntryIds) ? common.materialEntryIds : [];
    var materialEntries = [];
    var seenMaterialIds = {};
    materialIds.forEach(function (id) {
      if (seenMaterialIds[String(id)]) throw new Error('Material Entry ' + id + ' was selected more than once.');
      seenMaterialIds[String(id)] = true;
      var entry = state.materialEntries.filter(function (item) { return String(item.entryId) === String(id); })[0];
      if (!entry) throw new Error('Material Entry ' + id + ' was not found.');
      if (normalizeType(entry.confirmationType) === 'INVOICE') throw new Error('Material Entry ' + id + ' is an invoice confirmation and cannot be used in DC Entry.');
      if (entry.processedOn) throw new Error('Material Entry ' + id + ' is already processed.');
      materialEntries.push(entry);
    });

    var materialByLine = {};
    materialEntries.forEach(function (entry) {
      if (!entry.lineId) return;
      if (!materialByLine[entry.lineId]) materialByLine[entry.lineId] = [];
      materialByLine[entry.lineId].push(entry);
    });
    var fallbackGrnNo = '';
    created.forEach(function (arrival) {
      var sourceGrns = (materialByLine[arrival.linkedLineId] || []).filter(function (entry) {
        return text(entry.product).toLowerCase() === text(arrival.product).toLowerCase() && text(entry.grnNo);
      }).map(function (entry) { return text(entry.grnNo); }).filter(function (grn, index, list) {
        return list.indexOf(grn) === index;
      });
      if (sourceGrns.length > 1) throw new Error('The selected DC confirmations have different GRN numbers for ' + arrival.product + '.');
      if (sourceGrns.length) {
        arrival.grnNo = sourceGrns[0];
        return;
      }
      if (!fallbackGrnNo) fallbackGrnNo = grnNoForDc(dcDate);
      arrival.grnNo = fallbackGrnNo;
    });
    var grnNos = [];
    created.forEach(function (arrival) {
      if (arrival.grnNo && grnNos.indexOf(arrival.grnNo) < 0) grnNos.push(arrival.grnNo);
    });
    var grnNo = grnNos[0] || '';

    state.arrivals = state.arrivals.concat(created);
    materialEntries.forEach(function (entry) {
      entry.processedOn = stamp();
      entry.processedDcNo = dcNo;
      entry.updatedOn = stamp();
    });

    if (fallbackGrnNo) commitGrnNoDc(fallbackGrnNo);
    commit();
    var patch = dataPatch(materialIds.length);
    return {
      ok: true,
      grnNo: grnNo,
      grnNos: grnNos,
      ids: created.map(function (arrival) { return arrival.id; }),
      lines: patch.lines,
      arrivals: patch.arrivals,
      mismatches: patch.mismatches,
      materialEntries: materialIds.length ? materialEntriesWithLinkStatus(state.materialEntries) : undefined
    };
  }

  function apiGetInvoiceRecords(po) {
    return timed_('getInvoiceRecordsForPo server time', function () {
      var target = text(po);
      if (!target) return { transactions: [], finance: [] };
      var cacheName = srmInvoiceRecordsCacheName_(target);
      var cached = srmCacheGet_(cacheName);
      if (cached && String(cached.po || '').toLowerCase() === target.toLowerCase()) return cached.result;
      var state = readStore();
      var transactions = state.invoiceTransactions.filter(function (invoice) {
        return String(invoice.po || '').toLowerCase() === target.toLowerCase();
      }).map(function (invoice) {
        return {
          invoiceId: text(invoice.invoiceId), transactionId: text(invoice.transactionId), po: text(invoice.po),
          invNo: text(invoice.invNo), invDate: isoDate(invoice.invDate), grn: text(invoice.grn),
          grnNo: text(invoice.grnNo), referenceDcNo: text(invoice.referenceDcNo), invDcNo: text(invoice.invDcNo),
          linkedDcNos: Array.isArray(invoice.linkedDcNos) ? invoice.linkedDcNos.map(text).filter(Boolean) : [],
          product: text(invoice.product), invQty: num(invoice.invQty), invRate: num(invoice.invRate),
          invTotal: num(invoice.invTotal), invRoundOff: num(invoice.invRoundOff)
        };
      });
      var result = { transactions: transactions, finance: [] };
      srmCacheSet_(cacheName, { po: target, result: result });
      return result;
    });
  }

  function apiGetOpenDcs(po) {
    var state = readStore();
    var groups = dcGroupsForPo(state, text(po));
    return {
      ok: true,
      po: text(po),
      dcs: groups.map(function (group) {
        return {
          dcNo: group.dcNo, dcDate: group.dcDate, grnNo: group.grnNo, po: text(po),
          qty: group.qty, invoicedQty: group.invoicedQty, remainingQty: group.remainingQty,
          status: group.status,
          lines: group.lines.map(function (line) { return { lineId: line.lineId, product: line.product, qty: line.qty }; })
        };
      })
    };
  }

  function apiGetDCPendingInvoiceQueue(filters) {
    return timed_('getDCPendingInvoiceQueue server time', function () {
      var state = readStore();
      var options = filters && typeof filters === 'object' ? filters : {};
      var query = text(options.search).toLowerCase();
      var vendorFilter = text(options.vendor).toLowerCase();
      var departmentFilter = text(options.department).toLowerCase();
      var linesById = {};
      (state.pos || []).forEach(function (line) {
        if (line.lineId) linesById[text(line.lineId)] = line;
      });

      var linkedInvoiceIds = {};
      var linkedDcs = {};
      (state.invoiceTransactions || []).forEach(function (invoice) {
        var poKey = text(invoice.po).toLowerCase();
        var invoiceId = text(invoice.invoiceId).toLowerCase();
        if (poKey && invoiceId) linkedInvoiceIds[poKey + '|' + invoiceId] = true;
        (Array.isArray(invoice.linkedDcNos) ? invoice.linkedDcNos : []).forEach(function (dcNo) {
          var key = poKey + '|' + dcKey(dcNo);
          if (poKey && dcKey(dcNo)) linkedDcs[key] = true;
        });
      });

      var groups = {};
      (state.arrivals || []).forEach(function (arrival) {
        if (text(arrival.receiptStatus) !== 'Applied') return;
        var po = text(arrival.linkedPo);
        var dcNo = text(arrival.dcNo);
        if (!po || !dcNo) return;
        var poKey = po.toLowerCase();
        var key = poKey + '|' + dcKey(dcNo);
        var group = groups[key] || (groups[key] = {
          dcNo: dcNo, po: po, dcDates: [], receivedDates: [], grnNos: [],
          vendor: '', department: '', invoiceLinked: !!linkedDcs[key], lines: []
        });
        if (arrival.invoiceId && linkedInvoiceIds[poKey + '|' + text(arrival.invoiceId).toLowerCase()]) {
          group.invoiceLinked = true;
        }
        var line = linesById[text(arrival.linkedLineId)] || {};
        group.vendor = group.vendor || text(arrival.vendor || line.vendor);
        group.department = group.department || text(arrival.dept || line.dept);
        var dcDate = isoDate(arrival.dcDate);
        var receivedDate = isoDate(arrival.appliedOn || arrival.createdOn);
        if (dcDate) group.dcDates.push(dcDate);
        if (receivedDate) group.receivedDates.push(receivedDate);
        if (text(arrival.grnNo)) group.grnNos.push(text(arrival.grnNo));
        group.lines.push({
          id: text(arrival.id), product: text(arrival.product || line.product),
          packSize: text(arrival.packSize || line.packSize), category: text(arrival.category || line.category),
          grnNo: text(arrival.grnNo), receivedDate: receivedDate
        });
      });

      var today = isoDate(new Date());
      var todayMs = /^\d{4}-\d{2}-\d{2}$/.test(today) ? Date.parse(today + 'T00:00:00Z') : NaN;
      var records = Object.keys(groups).map(function (key) {
        var group = groups[key];
        var receivedDates = group.receivedDates.slice().sort();
        var receivedDate = receivedDates[0] || '';
        var dcDates = group.dcDates.slice().sort();
        var searchText = [group.dcNo, group.po, group.vendor, group.department].concat(group.grnNos).join(' ').toLowerCase();
        var pendingDays = 0;
        if (receivedDate && Number.isFinite(todayMs) && /^\d{4}-\d{2}-\d{2}$/.test(receivedDate)) {
          pendingDays = Math.max(0, Math.floor((todayMs - Date.parse(receivedDate + 'T00:00:00Z')) / 86400000));
        }
        return {
          id: key, dcNo: group.dcNo, dcDate: dcDates[0] || '', grnNos: financeUnique(group.grnNos),
          po: group.po, vendor: group.vendor, department: group.department,
          materialReceivedDate: receivedDate, pendingDays: pendingDays, invoiceStatus: 'Pending',
          invoiceLinked: group.invoiceLinked, searchText: searchText,
          lines: group.lines
        };
      }).filter(function (record) {
        if (record.invoiceLinked) return false;
        if (vendorFilter && record.vendor.toLowerCase() !== vendorFilter) return false;
        if (departmentFilter && record.department.toLowerCase() !== departmentFilter) return false;
        return !query || record.searchText.indexOf(query) >= 0;
      }).sort(function (a, b) {
        return String(b.materialReceivedDate).localeCompare(String(a.materialReceivedDate)) ||
          String(a.dcNo).localeCompare(String(b.dcNo));
      });
      var eligible = Object.keys(groups).map(function (key) { return groups[key]; }).filter(function (group) {
        var poKey = text(group.po).toLowerCase();
        return !group.invoiceLinked && !!poKey;
      });
      return {
        ok: true, pending: records, totalCount: records.length,
        departments: financeUnique(eligible.map(function (group) { return group.department; })).sort(),
        vendors: financeUnique(eligible.map(function (group) { return group.vendor; })).sort()
      };
    });
  }

  function apiSaveInvoice(payload) {
    var state = readStore();
    var p = payload || {};
    var po = text(p.po);
    var invNo = text(p.invNo);
    var invDate = isoDate(p.invDate);
    var taxType = text(p.taxType);
    var gstMode = normalizeGstMode(p.gstMode);
    var roundOff = numberOrZero(p.roundOff, 'Round Off');
    var discount = wholeRupeeDiscount(p.discount);
    if (!po) throw new Error('PO Number is required.');
    if (!invNo) throw new Error('Invoice No. is required.');
    if (!validIso(invDate)) throw new Error('Invoice Date must be a valid date.');
    if (taxType !== 'Intra-State' && taxType !== 'Inter-State') throw new Error('Invoice tax type must be Intra-State or Inter-State.');
    assertPoOpen(po);
    var lines = poLines(po);
    if (!lines.length) throw new Error('No product lines found for PO ' + po + '.');
    var poVendor = text(lines[0] && lines[0].vendor) || text(p.vendor);
    if (state.invoiceTransactions.some(function (invoice) {
      return text(invoice.invNo).toLowerCase() === invNo.toLowerCase() &&
        text(invoice.vendor).toLowerCase() === poVendor.toLowerCase();
    })) {
      throw new Error('Invoice ' + invNo + ' is already recorded for vendor ' + poVendor + '.');
    }
    var invoiceItems = selectedInvoiceItems(p.lines);
    if (!invoiceItems.length) throw new Error('Select at least one S.No row to invoice.');
    var selectedLineKeys = {};
    invoiceItems.forEach(function (item) { selectedLineKeys[text(item.lineId)] = true; });
    var ids = (Array.isArray(p.materialEntryIds) ? p.materialEntryIds : []).filter(function (id) {
      var entry = state.materialEntries.filter(function (item) { return String(item.entryId) === String(id); })[0];
      return !entry || !entry.lineId || !!selectedLineKeys[text(entry.lineId)];
    });
    var linkedDiscountInput = ids;
    for (var d = 0; d < linkedDiscountInput.length; d++) {
      var linkedEntry = state.materialEntries.filter(function (entry) { return String(entry.entryId) === String(linkedDiscountInput[d]); })[0];
      if (linkedEntry && Math.abs(r2(num(linkedEntry.discount)) - discount) > EPS_MONEY) {
        throw new Error('Discount does not match the linked invoice confirmation (' + r2(num(linkedEntry.discount)) + ').');
      }
    }

    var poLineIds = {};
    lines.forEach(function (line) { if (line.lineId) poLineIds[line.lineId] = true; });
    var byId = {};
    invoiceItems.forEach(function (item) {
      var id = text(item.lineId);
      if (!id || byId[id] || !poLineIds[id]) throw new Error('Every invoice row must reference a unique PO line.');
      byId[id] = item;
    });

    var lineQtyById = {};
    invoiceItems.forEach(function (item) { lineQtyById[text(item.lineId)] = r4(num(item.invQty)); });
    var selectedDcInput = Array.isArray(p.dcNumbers) ? p.dcNumbers : (Array.isArray(p.dcNos) ? p.dcNos : []);
    var selectedDcByKey = {};
    selectedDcInput.forEach(function (value) {
      var key = dcKey(value);
      if (key) selectedDcByKey[key] = text(value);
    });
    var dcGroups = dcGroupsForPo(state, po);
    var selectedGroups = Object.keys(selectedDcByKey).map(function (key) {
      var group = dcGroups.filter(function (item) { return item.key === key; })[0];
      if (!group) throw new Error('DC ' + selectedDcByKey[key] + ' was not found for PO ' + po + '.');
      if (group.status === 'Closed') throw new Error('DC ' + group.dcNo + ' is already invoiced and cannot be invoiced again.');
      return group;
    });
    var selectedDcKeys = {};
    selectedGroups.forEach(function (group) { selectedDcKeys[dcKey(group.dcNo)] = true; });
    var effectiveGroups = dcGroups.filter(function (group) { return selectedDcKeys[dcKey(group.dcNo)]; });
    var selectedDcText = effectiveGroups.map(function (group) { return group.dcNo; }).join(', ');

    var invoiceId = 'INV-' + uuid();
    var grnNo = grnNoForInvoice(invDate);
    var transactions = [];
    var invoiceQtyTotal = 0;
    var roundOffApplied = false;
    var discountApplied = false;
    lines.forEach(function (line, index) {
      if (!byId[line.lineId]) return;
      var item = byId[line.lineId];
      var q = r4(numberOrZero(item.invQty, 'Invoice Qty'));
      var rate = numberOrZero(item.invRate, 'Invoice Rate');
      var gst = numberOrZero(item.invGst, 'Invoice GST %');
      var hasRate = String(item.invRate === null || item.invRate === undefined ? '' : item.invRate).trim() !== '' && String(item.invRate).trim() !== '-';
      var hasGst = String(item.invGst === null || item.invGst === undefined ? '' : item.invGst).trim() !== '' && String(item.invGst).trim() !== '-';
      if (q < 0 || rate < 0 || gst < 0) throw new Error('Invoice qty, rate and GST cannot be negative for ' + line.product + '.');
      if (!(q > EPS)) throw new Error('S.No ' + (index + 1) + ': Invoice Qty must be greater than zero');
      if (q > EPS && !hasRate) throw new Error('Invoice Rate is required for ' + line.product + '.');
      if (q > EPS && !hasGst) throw new Error('Invoice GST % is required for ' + line.product + '.');
      if (q <= EPS && (hasRate || hasGst)) throw new Error('Enter Invoice Qty for ' + line.product + ' or clear its Rate and GST %.');
      if (q <= EPS) return;
      assertInvoiceWithinPo(line, q, pendingInvoiceConfirmationQty(state, line.po, line.lineId, ids));
      var lineGrnDc = invoiceLineGrnDc(state, line.lineId);
      var money = invoiceMoney(q, rate, gst, discountApplied ? 0 : discount, gstMode);
      var amount = money.preGst;
      var gstAmount = money.gstAmount;
      if (taxType === 'Intra-State') gstAmount = r2(money.cgst + money.sgst);
      else if (taxType === 'Inter-State') gstAmount = r2(money.igst);
      transactions.push({
        transactionId: invoiceId + ':' + line.lineId, invoiceId: invoiceId, po: line.po,
        poDate: line.poDate, dept: line.dept, vendor: line.vendor, lineId: line.lineId,
        lineNo: line.lineNo, product: line.product, category: line.category, packSize: line.packSize,
        poQty: num(line.poQty), poRate: num(line.poRate), poGst: num(line.poGst), poTotal: num(line.poTotal),
        invNo: invNo, invDate: invDate, invQty: q, invRate: rate, invGst: gst,
        invAmount: amount, invDiscount: money.discount, invNetAmount: money.net,
        invGstAmount: gstAmount, invTotal: r2(money.net + gstAmount),
        invRoundOff: roundOffApplied ? 0 : r2(roundOff), taxType: taxType, gstMode: gstMode,
        grn: lineGrnDc.grn, dcNo: lineGrnDc.dcNo,
        referenceDcNo: selectedDcText || text(item.invDcNo),
        linkedDcNos: effectiveGroups.map(function (group) { return group.dcNo; }),
        attachmentRef: text(p.attachmentRef), remarks: text(p.remarks),
        createdOn: stamp(), grnNo: grnNo
      });
      roundOffApplied = true;
      discountApplied = true;
      invoiceQtyTotal += q;
    });
    if (!transactions.length) throw new Error('Enter an invoice quantity for at least one product.');
    var selectedMaterialEntries = [];
    var seenMaterialIds = {};
    ids.forEach(function (id) {
      if (seenMaterialIds[String(id)]) throw new Error('Material Entry ' + id + ' was selected more than once.');
      seenMaterialIds[String(id)] = true;
      var entry = state.materialEntries.filter(function (item) { return String(item.entryId) === String(id); })[0];
      if (!entry) throw new Error('Material Entry ' + id + ' was not found.');
      if (normalizeType(entry.confirmationType) !== 'INVOICE') throw new Error('Material Entry ' + id + ' is not an invoice confirmation.');
      if (entry.processedOn || entry.appliedInvoiceId) throw new Error('Invoice confirmation ' + id + ' is already processed.');
      if (entry.po && String(entry.po).toLowerCase() !== po.toLowerCase()) throw new Error('Invoice confirmation ' + id + ' belongs to a different PO.');
      if (entry.invNo && text(entry.invNo).toLowerCase() !== invNo.toLowerCase()) throw new Error('Invoice confirmation ' + id + ' belongs to a different invoice.');
      selectedMaterialEntries.push(entry);
    });
    if (selectedMaterialEntries.length) {
      var linkedRoundOff = r2(selectedMaterialEntries.map(function (entry) { return num(entry.roundOff); }).filter(function (value) { return Math.abs(value) > EPS; })[0] || 0);
      if (Math.abs(linkedRoundOff - r2(roundOff)) > EPS_MONEY) throw new Error('Round Off does not match the linked invoice confirmation (' + linkedRoundOff + ').');
      roundOff = linkedRoundOff;
      transactions.forEach(function (transaction, index) { transaction.invRoundOff = index === 0 ? roundOff : 0; });
    }
    var confirmationGrns = [];
    selectedMaterialEntries.forEach(function (entry) {
      var sourceGrn = text(entry.grnNo);
      if (sourceGrn && confirmationGrns.indexOf(sourceGrn) < 0) confirmationGrns.push(sourceGrn);
    });
    if (confirmationGrns.length > 1) throw new Error('The selected invoice confirmations have different GRN numbers.');
    var allocatedInvoiceGrn = confirmationGrns.length ? '' : grnNoForInvoice(invDate);
    grnNo = confirmationGrns[0] || allocatedInvoiceGrn;
    transactions.forEach(function (transaction) { transaction.grnNo = grnNo; });

    var invoiceAllocationByLine = {};
    Object.keys(lineQtyById).forEach(function (lineId) {
      invoiceAllocationByLine[lineId] = r4(Math.max(num(lineQtyById[lineId]), 0));
    });
    if (effectiveGroups.length) {
      Object.keys(invoiceAllocationByLine).forEach(function (lineId) {
        var available = r4(effectiveGroups.reduce(function (total, group) {
          return r4(total + group.arrivals.reduce(function (groupTotal, arrival) {
            if (String(arrival.linkedLineId) !== String(lineId)) return groupTotal;
            return r4(groupTotal + Math.max(num(arrival.recQty) - num(arrival.invoicedQty), 0));
          }, 0));
        }, 0));
        if (invoiceAllocationByLine[lineId] > available + EPS) {
          var targetLine = lines.filter(function (line) { return String(line.lineId) === String(lineId); })[0];
          var serial = targetLine ? (num(targetLine.lineNo) || lines.indexOf(targetLine) + 1) : '';
          throw new Error('Invoice Qty cannot exceed Material Qty ' + available + ' for S.No ' + serial);
        }
      });
    }
    var linkedDcResults = effectiveGroups.map(function (group) {
      group.arrivals.forEach(function (arrival) {
        var remaining = r4(Math.max(num(arrival.recQty) - num(arrival.invoicedQty), 0));
        var remainingInvoice = r4(Math.max(num(invoiceAllocationByLine[arrival.linkedLineId]), 0));
        if (remaining <= EPS || remainingInvoice <= EPS) return;
        var allocated = r4(Math.min(remaining, remainingInvoice));
        invoiceAllocationByLine[arrival.linkedLineId] = r4(Math.max(num(invoiceAllocationByLine[arrival.linkedLineId]) - allocated, 0));
        arrival.invoicedQty = r4(num(arrival.invoicedQty) + allocated);
        arrival.invoiceId = invoiceId;
        arrival.invoicedInvNo = invNo;
        arrival.invoicedOn = stamp();
      });
      var closed = group.arrivals.every(function (arrival) { return num(arrival.invoicedQty) >= num(arrival.recQty) - EPS; });
      var invoicedQty = r4(group.arrivals.reduce(function (total, arrival) { return total + num(arrival.invoicedQty); }, 0));
      group.arrivals.forEach(function (arrival) {
        arrival.invoiceStatus = closed ? 'Closed' : (num(arrival.invoicedQty) > EPS ? 'Partially Invoiced' : 'Open');
        if (closed) arrival.closedOn = stamp();
      });
      return {
        dcNo: group.dcNo, status: closed ? 'Closed' : (invoicedQty > EPS ? 'Partially Invoiced' : 'Open'),
        qty: group.qty, invoicedQty: invoicedQty, remainingQty: r4(Math.max(group.qty - invoicedQty, 0))
      };
    });

    state.invoiceTransactions = state.invoiceTransactions.concat(transactions);
    if (!state.financeSubmissions.some(function (finance) { return String(finance.invoiceId) === invoiceId; })) {
      state.financeSubmissions.push({ invoiceId: invoiceId, po: po, invNo: invNo, sentStatus: 'Pending', sentDate: '', sentAt: '', updatedOn: stamp() });
    }
    selectedMaterialEntries.forEach(function (entry) {
      entry.processedOn = stamp();
      entry.appliedInvoiceId = invoiceId;
      entry.updatedOn = stamp();
    });

    if (allocatedInvoiceGrn) commitGrnNoInvoice(allocatedInvoiceGrn);
    commit();
    var patch = dataPatch(ids.length);
    var roundOffTotal = r2(transactions.reduce(function (total, item) { return total + num(item.invRoundOff); }, 0));
    var grandTotal = r2(transactions.reduce(function (total, item) { return total + num(item.invTotal); }, 0) + roundOffTotal);
    return {
      ok: true, po: po, invoiceId: invoiceId, grnNo: grnNo,
      lines: patch.lines, linkedDcs: linkedDcResults,
      invoiceQtyTotal: r4(invoiceQtyTotal),
      discountTotal: r2(transactions.reduce(function (total, item) { return total + num(item.invDiscount); }, 0)),
      roundOffTotal: roundOffTotal, grandTotal: grandTotal,
      materialEntries: ids.length ? materialEntriesWithLinkStatus(state.materialEntries) : null,
      data: patch,
      invoices: { transactions: apiGetInvoiceRecords(po).transactions, finance: financeRecords(po) }
    };
  }

  function financeUnique(values) {
    var seen = {};
    return (values || []).map(text).filter(function (value) {
      var key = value.toLowerCase();
      if (!value || seen[key]) return false;
      seen[key] = true;
      return true;
    });
  }

  function financeQueueIndexFromCache(version) {
    var prefix = 'financeQueueIndex:' + version + ':';
    var manifest = srmCacheGet_(prefix + 'manifest');
    if (!manifest || manifest.version !== version || !Number.isFinite(Number(manifest.chunks))) return null;
    var records = [];
    for (var i = 0; i < Number(manifest.chunks); i++) {
      var chunk = srmCacheGet_(prefix + i);
      if (!Array.isArray(chunk)) return null;
      records = records.concat(chunk);
    }
    return records.length === Number(manifest.count) ? records : null;
  }

  function financeQueueIndex() {
    var properties = PropertiesService.getScriptProperties();
    var version = 'v3:' + (properties.getProperty('SRM_FINANCE_QUEUE_CACHE_VERSION') || '0');
    var cached = financeQueueIndexFromCache(version);
    if (cached) return cached;
    version = 'v3:' + (properties.getProperty('SRM_FINANCE_QUEUE_CACHE_VERSION') || '0');
    cached = financeQueueIndexFromCache(version);
    if (cached) return cached;

    var state = readStore();
      var transactions = state.invoiceTransactions;
      var submissions = state.financeSubmissions;
      var byInvoice = {};
      submissions.forEach(function (record) {
        var id = text(record.invoiceId);
        if (id && !byInvoice[id]) byInvoice[id] = record;
      });
      var grouped = {};
      transactions.forEach(function (invoice) {
        var id = text(invoice.invoiceId);
        if (!id) return;
        var record = grouped[id] || (grouped[id] = {
          invoiceId: id, invNo: text(invoice.invNo), vendor: text(invoice.vendor), po: text(invoice.po),
          department: text(invoice.dept), invDate: isoDate(invoice.invDate), submittedDate: '',
          sentStatus: 'Pending', sentDate: '', sentAt: '', totalAmount: 0, lineCount: 0, roundOff: 0,
          grnNos: [], dcNos: [], searchText: ''
        });
        var finance = byInvoice[id];
        record.sentStatus = finance && text(finance.sentStatus) === 'Sent' ? 'Sent' : 'Pending';
        record.sentDate = record.sentStatus === 'Sent' && finance ? isoDate(finance.sentDate) : '';
        record.sentAt = record.sentStatus === 'Sent' && finance
          ? text(finance.sentAt)
          : '';
        record.submittedDate = record.sentStatus === 'Sent' ? record.sentDate : '';
        record.totalAmount = r2(record.totalAmount + num(invoice.invTotal));
        record.lineCount++;
        if (!record.roundOff && num(invoice.invRoundOff)) record.roundOff = num(invoice.invRoundOff);
        record.grnNos = record.grnNos.concat([invoice.grnNo, invoice.grn]);
        record.dcNos = record.dcNos.concat(invoice.linkedDcNos || [], [invoice.dcNo, invoice.referenceDcNo]);
        record.searchText += ' ' + [invoice.product, invoice.grnNo, invoice.grn, invoice.dcNo, invoice.referenceDcNo].map(text).join(' ');
      });

      var records = Object.keys(grouped).map(function (id) {
        var record = grouped[id];
        record.totalAmount = r2(record.totalAmount + record.roundOff);
        record.grnNos = financeUnique(record.grnNos);
        record.dcNos = financeUnique(record.dcNos);
        record.searchText = [record.invoiceId, record.invNo, record.vendor, record.po, record.department]
          .concat(record.grnNos, record.dcNos, [record.searchText]).join(' ').toLowerCase();
        return record;
      }).sort(function (a, b) { return String(a.invNo || '').localeCompare(String(b.invNo || '')); });

      var prefix = 'financeQueueIndex:' + version + ':';
      var chunkSize = 40;
      var chunks = Math.ceil(records.length / chunkSize);
      for (var chunkIndex = 0; chunkIndex < chunks; chunkIndex++) {
        srmCacheSet_(prefix + chunkIndex, records.slice(chunkIndex * chunkSize, (chunkIndex + 1) * chunkSize));
      }
      srmCacheSet_(prefix + 'manifest', { version: version, count: records.length, chunks: chunks });
      return records;
  }

  function apiGetFinanceQueue(page, filters) {
    return timed_('getFinanceSubmissionQueue server time', function () {
      var records = financeQueueIndex();
      var options = filters && typeof filters === 'object' ? filters : { search: filters };
      var query = text(options.search).toLowerCase();
      var vendor = text(options.vendor).toLowerCase();
      var department = text(options.department).toLowerCase();
      var status = text(options.status);
      var fromDate = text(options.fromDate);
      var toDate = text(options.toDate);
      var matches = records.filter(function (record) {
        if (query && record.searchText.indexOf(query) < 0) return false;
        if (vendor && record.vendor.toLowerCase() !== vendor) return false;
        if (department && record.department.toLowerCase() !== department) return false;
        if (fromDate && (!record.invDate || record.invDate < fromDate)) return false;
        if (toDate && (!record.invDate || record.invDate > toDate)) return false;
        return true;
      });
      var statusFiltered = status === 'Pending' || status === 'Sent'
        ? matches.filter(function (record) { return record.sentStatus === status; })
        : matches;
      var pending = matches.filter(function (record) { return record.sentStatus !== 'Sent'; });
      var pageSize = 50;
      var currentPage = Math.max(1, Math.floor(num(page) || 1));
      var start = (currentPage - 1) * pageSize;
      return {
        finance: statusFiltered.slice(start, start + pageSize).map(function (record) {
          return {
            invoiceId: record.invoiceId, invNo: record.invNo, vendor: record.vendor, po: record.po,
            department: record.department, grnNos: record.grnNos, dcNos: record.dcNos,
            invDate: record.invDate, submittedDate: record.submittedDate,
            sentStatus: record.sentStatus, sentDate: record.sentDate, sentAt: record.sentAt,
            totalAmount: record.totalAmount, lineCount: record.lineCount
          };
        }),
        page: currentPage, pageSize: pageSize, hasMore: start + pageSize < statusFiltered.length,
        totalCount: statusFiltered.length,
        totalAmount: r2(statusFiltered.reduce(function (total, record) { return total + num(record.totalAmount); }, 0)),
        stats: {
          totalCount: matches.length,
          pendingCount: pending.length,
          sentCount: matches.length - pending.length,
          totalAmount: r2(matches.reduce(function (total, record) { return total + num(record.totalAmount); }, 0)),
          pendingAmount: r2(pending.reduce(function (total, record) { return total + num(record.totalAmount); }, 0))
        },
        vendors: financeUnique(records.map(function (record) { return record.vendor; })).sort(),
        departments: financeUnique(records.map(function (record) { return record.department; })).sort()
      };
    });
  }

  function apiGetFinanceDetails(invoiceId) {
    return timed_('getFinanceSubmissionDetails server time', function () {
      var state = readStore();
      var id = text(invoiceId);
      var transactions = state.invoiceTransactions.filter(function (item) { return text(item.invoiceId) === id; });
      if (!transactions.length) throw new Error('Invoice submission was not found.');
      var first = transactions[0];
      var finance = state.financeSubmissions.filter(function (item) { return text(item.invoiceId) === id; })[0] || {};
      var lineIds = {};
      transactions.forEach(function (item) { if (item.lineId) lineIds[text(item.lineId)] = true; });
      var mismatches = (state.mismatches || []).filter(function (item) {
        return item.active && lineIds[text(item.lineId)];
      }).map(function (item) {
        return { type: text(item.type), product: text(item.product), remarks: text(item.remarks), resolution: text(item.resolution) };
      });
      var roundOff = 0;
      var preGst = 0;
      var gst = 0;
      var discount = 0;
      var grandTotal = 0;
      transactions.forEach(function (item) {
        preGst += num(item.invNetAmount);
        gst += num(item.invGstAmount);
        discount += num(item.invDiscount);
        grandTotal += num(item.invTotal);
        if (!roundOff && num(item.invRoundOff)) roundOff = num(item.invRoundOff);
      });
      var grnNos = [];
      var dcNos = [];
      transactions.forEach(function (item) {
        grnNos = grnNos.concat([item.grnNo, item.grn]);
        dcNos = dcNos.concat(item.linkedDcNos || [], [item.dcNo, item.referenceDcNo]);
      });
      var invoiceCreatedDates = transactions.map(function (item) { return isoDate(item.createdOn); }).filter(Boolean).sort();
      var sentStatus = text(finance.sentStatus) === 'Sent' ? 'Sent' : 'Pending';
      var sentDate = sentStatus === 'Sent' ? isoDate(finance.sentDate) : '';
      var sentAt = sentStatus === 'Sent'
        ? text(finance.sentAt)
        : '';
      var remarks = financeUnique(transactions.map(function (item) { return item.remarks; }));
      var attachments = financeUnique(transactions.map(function (item) { return item.attachmentRef; }));
      var submittedDate = sentDate;
      var timeline = [{ status: 'Invoice recorded', date: invoiceCreatedDates[0] || '', actor: '' }];
      if (sentStatus === 'Sent') timeline.push({ status: 'Sent to Finance', date: sentAt || sentDate, actor: '' });
      return {
        invoiceId: id, invNo: text(first.invNo), vendor: text(first.vendor), po: text(first.po),
        department: text(first.dept), invDate: isoDate(first.invDate), submittedDate: submittedDate,
        sentStatus: sentStatus, sentDate: sentDate, sentAt: sentAt, grnNos: financeUnique(grnNos), dcNos: financeUnique(dcNos),
        items: transactions.map(function (item) {
          return {
            product: text(item.product), quantity: num(item.invQty), rate: num(item.invRate),
            gstPercent: num(item.invGst), amount: num(item.invAmount), discount: num(item.invDiscount),
            preGstAmount: num(item.invNetAmount), gstAmount: num(item.invGstAmount),
            total: num(item.invTotal), lineId: text(item.lineId)
          };
        }),
        totals: {
          preGst: r2(preGst), gst: r2(gst), discount: r2(discount),
          roundOff: r2(roundOff), grandTotal: r2(grandTotal + roundOff)
        },
        remarks: remarks.join('\n'), attachments: attachments, mismatches: mismatches, timeline: timeline
      };
    });
  }

  function apiSaveFinance(payload) {
    var state = readStore();
    var p = payload || {};
    var invoiceId = text(p.invoiceId);
    var status = text(p.sentStatus).toLowerCase() === 'not sent' ? 'Pending'
      : text(p.sentStatus).charAt(0).toUpperCase() + text(p.sentStatus).slice(1).toLowerCase();
    if (!invoiceId) throw new Error('Invoice record was not found.');
    if (status !== 'Sent' && status !== 'Pending') throw new Error('Choose Pending or Sent.');
    var transaction = state.invoiceTransactions.filter(function (item) { return String(item.invoiceId) === invoiceId; })[0];
    if (!transaction) throw new Error('Invoice record was not found.');
    var record = state.financeSubmissions.filter(function (item) { return String(item.invoiceId) === invoiceId; })[0];
    var created = false;
    if (!record) {
      record = { invoiceId: invoiceId, po: transaction.po, invNo: transaction.invNo, sentStatus: 'Pending', sentDate: '', sentAt: '', updatedOn: '' };
      state.financeSubmissions.push(record);
      created = true;
    }
    var wasSent = text(record.sentStatus) === 'Sent';
    if (status === 'Sent' && wasSent) {
      return {
        ok: true, invoiceId: invoiceId, sentStatus: 'Sent',
        sentDate: isoDate(record.sentDate), sentAt: text(record.sentAt),
        updatedOn: record.updatedOn || '',
        finance: financeRecords(transaction.po).filter(function (item) { return String(item.invoiceId) === invoiceId; })[0] || null
      };
    }
    var updatedOn = stamp();
    if (status === 'Sent') {
      var sentAtDate = new Date();
      var sentAt = Utilities.formatDate(sentAtDate, 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss') +
        '.' + String(sentAtDate.getMilliseconds()).padStart(3, '0');
      record.sentStatus = 'Sent';
      record.sentAt = sentAt;
      record.sentDate = sentAt.slice(0, 10);
      record.updatedOn = updatedOn;
      commit();
    } else {
      var hadSubmissionDate = !!text(record.sentDate) || !!text(record.sentAt);
      record.sentStatus = 'Pending';
      record.sentDate = '';
      record.sentAt = '';
      if (wasSent || hadSubmissionDate || created) {
        record.updatedOn = updatedOn;
        commit();
      }
    }
    return {
      ok: true, invoiceId: invoiceId, sentStatus: record.sentStatus,
      sentDate: record.sentDate || '', sentAt: record.sentAt || '',
      updatedOn: record.updatedOn,
      finance: financeRecords(transaction.po).filter(function (item) { return String(item.invoiceId) === invoiceId; })[0] || null
    };
  }

  function apiSaveMismatch(payload) {
    var state = readStore();
    var id = text(payload && payload.id);
    if (!id) throw new Error('Mismatch ID is required.');
    var mismatch = state.mismatches.filter(function (item) { return String(item.id) === id; })[0];
    if (!mismatch) throw new Error('Mismatch ' + id + ' not found.');
    if (mismatch.po) assertPoOpen(mismatch.po);
    mismatch.remarks = text(payload.remarks);
    mismatch.resolution = text(payload.resolution || mismatch.resolution || 'Open');
    mismatch.updatedOn = stamp();
    mismatch.resolvedOn = mismatch.resolution === 'Resolved' ? stamp() : '';
    commit();
    derive();
    return { ok: true, data: dataPatch() };
  }

  function apiSaveMaterialEntries(payload) {
    var state = readStore();
    var p = payload || {};
    var lines = Array.isArray(p.lines) ? p.lines : [];
    if (!lines.length) throw new Error('Add at least one product line.');
    validateMaterialPoLink(p.po, p.vendor);
    var created = [];
    var seen = {};
    lines.forEach(function (line, index) {
      var entry = buildMaterialEntry(Object.assign({}, p, line || {}), null);
      numberOrZero(line.recQty, 'Received Qty');
      validateMaterialDocument(entry);
      validateMaterialLine(line, entry, index + 1);
      var key = text(entry.product).toLowerCase();
      if (seen[key]) throw new Error('Line ' + (index + 1) + ': Product "' + entry.product + '" is already listed above.');
      seen[key] = true;
      if (duplicateMaterial(entry)) throw new Error('Line ' + (index + 1) + ': a confirmation for ' + entry.product + ' with this document already exists.');
      created.push(entry);
    });
    if (created.some(function (entry) { return normalizeType(entry.confirmationType) !== normalizeType(created[0].confirmationType); })) {
      throw new Error('A saved confirmation cannot mix DC and Invoice lines.');
    }
    var used = state.materialEntries.map(function (entry) { return entry.entryId; });
    created.forEach(function (entry) {
      entry.entryId = uniqueMaterialEntryId(used);
      used.push(entry.entryId);
    });
    var isInvoice = normalizeType(created[0].confirmationType) === 'INVOICE';
    var entryDate = created[0].dcDate || created[0].invDate;
    var grnNo = isInvoice ? grnNoForInvoice(entryDate) : grnNoForDc(entryDate);
    created.forEach(function (entry) { entry.grnNo = grnNo; });
    state.materialEntries = state.materialEntries.concat(created);
    if (isInvoice) commitGrnNoInvoice(grnNo); else commitGrnNoDc(grnNo);
    commit();
    derive();
    return materialResponse(created);
  }

  function apiSaveMaterialEntry(payload) {
    return apiSaveMaterialEntries([payload]);
  }

  function apiUpdateMaterialEntry(payload) {
    var state = readStore();
    var id = text(payload && payload.entryId);
    if (!id) throw new Error('Material Entry ID is required.');
    var current = state.materialEntries.filter(function (entry) { return String(entry.entryId) === id; })[0];
    if (!current) throw new Error('Material Entry ' + id + ' was not found.');
    if (current.processedOn || current.appliedInvoiceId) throw new Error('This Material Entry is already processed and cannot be edited.');
    validateMaterialPoLink(payload.po, payload.vendor);
    var entry = buildMaterialEntry(payload, current);
    numberOrZero(payload.recQty, 'Received Qty');
    validateMaterialDocument(entry);
    validateMaterialLine(payload, entry, 0);
    if (duplicateMaterial(entry, id)) throw new Error('A confirmation for ' + entry.product + ' with this document already exists.');
    Object.keys(entry).forEach(function (key) { current[key] = entry[key]; });
    commit();
    derive();
    return materialResponse(current);
  }

  function apiSaveGmailInvoice(payload) {
    var state = readStore();
    var p = payload || {};
    var invNo = text(p.invNo);
    var invDate = isoDate(p.invDate);
    var taxType = text(p.taxType);
    var gstMode = normalizeGstMode(p.gstMode);
    var roundOff = numberOrZero(p.roundOff, 'Round Off');
    var discount = wholeRupeeDiscount(p.discount);
    if (!text(p.vendor)) throw new Error('Vendor is required for an invoice confirmation.');
    if (!invNo || !validIso(invDate)) throw new Error('Invoice No. and a valid Invoice Date are required.');
    if (taxType !== 'Intra-State' && taxType !== 'Inter-State') throw new Error('Select an invoice tax type.');
    var vendorKey = text(p.vendor).toLowerCase();
    var duplicateInvoice = state.materialEntries.some(function (entry) {
      return text(entry.invNo).toLowerCase() === invNo.toLowerCase() && text(entry.vendor).toLowerCase() === vendorKey;
    }) || state.invoiceTransactions.some(function (invoice) {
      return text(invoice.invNo).toLowerCase() === invNo.toLowerCase() && text(invoice.vendor).toLowerCase() === vendorKey;
    });
    if (duplicateInvoice) throw new Error('Invoice ' + invNo + ' is already recorded for vendor ' + text(p.vendor) + '.');
    var lines = selectedInvoiceItems(p.lines);
    if (!lines.length) throw new Error('Select at least one S.No row to save an invoice confirmation.');
    var created = [];
    var seen = {};
    var preGstTotal = 0;
    var gstTotal = 0;
    lines.forEach(function (line, index) {
      var entry = buildMaterialEntry(Object.assign({}, p, line || {}, { confirmationType: 'INVOICE' }), null);
      numberOrZero(line.recQty, 'Invoice Qty');
      var rate = numberOrZero(line.invRate, 'Invoice Rate');
      var gst = numberOrZero(line.invGst, 'Invoice GST %');
      entry.invNo = invNo;
      entry.invDate = invDate;
      entry.taxType = taxType;
      entry.gstMode = gstMode;
      entry.roundOff = r2(roundOff);
      entry.invRate = rate;
      entry.invGst = gst;
      var money = invoiceMoney(num(line.recQty), rate, gst, index === 0 ? discount : 0, gstMode);
      var lineGstAmount = taxType === 'Inter-State' ? r2(money.igst) : r2(money.cgst + money.sgst);
      entry.discount = money.discount;
      entry.invAmount = money.preGst;
      entry.invNetAmount = money.net;
      entry.invGstAmount = lineGstAmount;
      entry.invTotal = r2(money.net + lineGstAmount);
      preGstTotal = r2(preGstTotal + entry.invAmount);
      gstTotal = r2(gstTotal + entry.invGstAmount);
      validateMaterialDocument(entry);
      var sno = line.sno || index + 1;
      validateMaterialLine(line, entry, sno);
      var key = text(entry.product).toLowerCase();
      if (seen[key]) throw new Error('S.No ' + sno + ': Product "' + entry.product + '" is already listed above.');
      seen[key] = true;
      if (duplicateMaterial(entry)) throw new Error('S.No ' + sno + ': a confirmation for ' + entry.product + ' with this invoice already exists.');
      created.push(entry);
    });
    preGstTotal = r2(preGstTotal);
    gstTotal = r2(gstTotal);
    roundOff = r2(roundOff);
    discount = Math.min(discount, preGstTotal);
    var netTotal = r2(Math.max(0, preGstTotal - discount));
    var grandTotal = r2(netTotal + gstTotal + roundOff);
    created.forEach(function (entry) { entry.invGrandTotal = grandTotal; });
    var used = state.materialEntries.map(function (entry) { return entry.entryId; });
    created.forEach(function (entry) {
      entry.entryId = uniqueMaterialEntryId(used);
      used.push(entry.entryId);
    });
    var grnNo = grnNoForInvoice(invDate);
    created.forEach(function (entry) { entry.grnNo = grnNo; });
    state.materialEntries = state.materialEntries.concat(created);
    commitGrnNoInvoice(grnNo);
    commit();
    derive();
    return Object.assign(materialResponse(created), {
      invNo: invNo, invDate: invDate, vendor: text(p.vendor), preGstTotal: preGstTotal,
      discountTotal: discount, gstTotal: gstTotal, roundOff: roundOff, grandTotal: grandTotal, grnNo: grnNo
    });
  }

  function apiUpdateGmailInvoiceConfirmation(payload) {
    var state = readStore();
    var p = payload || {};
    var ids = Array.isArray(p.entryIds) ? p.entryIds.map(function (id) { return text(id); }).filter(Boolean) : [];
    if (!ids.length && text(p.entryId)) ids = [text(p.entryId)];
    if (!ids.length) throw new Error('Invoice confirmation ID is required.');
    var current = ids.map(function (id) {
      return state.materialEntries.filter(function (entry) { return String(entry.entryId) === String(id); })[0];
    }).filter(Boolean);
    if (!current.length) throw new Error('Invoice confirmation was not found.');
    if (current.length !== ids.length) throw new Error('Some invoice confirmation lines could not be found. Refresh and try again.');
    current.forEach(function (entry) {
      if (normalizeType(entry.confirmationType) !== 'INVOICE') throw new Error('Only invoice confirmations can be edited here.');
      if (entry.processedOn || entry.appliedInvoiceId) throw new Error('This invoice confirmation is already processed and cannot be edited.');
    });

    var invNo = text(p.invNo);
    var invDate = isoDate(p.invDate);
    var taxType = text(p.taxType);
    var gstMode = normalizeGstMode(p.gstMode);
    var roundOff = numberOrZero(p.roundOff, 'Round Off');
    var discount = wholeRupeeDiscount(p.discount);
    if (!text(p.vendor)) throw new Error('Vendor is required for an invoice confirmation.');
    if (!invNo || !validIso(invDate)) throw new Error('Invoice No. and a valid Invoice Date are required.');
    if (taxType !== 'Intra-State' && taxType !== 'Inter-State') throw new Error('Select an invoice tax type.');

    var keep = {};
    ids.forEach(function (id) { keep[String(id)] = true; });
    var vendorKey = text(p.vendor).toLowerCase();
    var duplicateInvoice = state.materialEntries.some(function (entry) {
      if (keep[String(entry.entryId)]) return false;
      return text(entry.invNo).toLowerCase() === invNo.toLowerCase() && text(entry.vendor).toLowerCase() === vendorKey;
    }) || state.invoiceTransactions.some(function (invoice) {
      return text(invoice.invNo).toLowerCase() === invNo.toLowerCase() && text(invoice.vendor).toLowerCase() === vendorKey;
    });
    if (duplicateInvoice) throw new Error('Invoice ' + invNo + ' is already recorded for vendor ' + text(p.vendor) + '.');

    var lines = selectedInvoiceItems(p.lines);
    if (!lines.length) throw new Error('Select at least one S.No row to save an invoice confirmation.');
    var created = [];
    var seen = {};
    var preGstTotal = 0;
    var gstTotal = 0;
    lines.forEach(function (line, index) {
      var base = current[index] || current[0] || {};
      var entry = buildMaterialEntry(Object.assign({}, p, line || {}, { confirmationType: 'INVOICE' }), base);
      numberOrZero(line.recQty, 'Invoice Qty');
      var rate = numberOrZero(line.invRate, 'Invoice Rate');
      var gst = numberOrZero(line.invGst, 'Invoice GST %');
      entry.invNo = invNo;
      entry.invDate = invDate;
      entry.taxType = taxType;
      entry.gstMode = gstMode;
      entry.roundOff = r2(roundOff);
      entry.grnNo = text(current[0].grnNo);
      entry.invRate = rate;
      entry.invGst = gst;
      var money = invoiceMoney(num(line.recQty), rate, gst, index === 0 ? discount : 0, gstMode);
      var lineGstAmount = taxType === 'Inter-State' ? r2(money.igst) : r2(money.cgst + money.sgst);
      entry.discount = money.discount;
      entry.invAmount = money.preGst;
      entry.invNetAmount = money.net;
      entry.invGstAmount = lineGstAmount;
      entry.invTotal = r2(money.net + lineGstAmount);
      preGstTotal = r2(preGstTotal + entry.invAmount);
      gstTotal = r2(gstTotal + entry.invGstAmount);
      validateMaterialDocument(entry);
      var sno = line.sno || index + 1;
      validateMaterialLine(line, entry, sno);
      var key = text(entry.product).toLowerCase();
      if (seen[key]) throw new Error('S.No ' + sno + ': Product "' + entry.product + '" is already listed above.');
      seen[key] = true;
      if (duplicateMaterial(entry, entry.entryId)) throw new Error('S.No ' + sno + ': a confirmation for ' + entry.product + ' with this invoice already exists.');
      created.push(entry);
    });
    roundOff = r2(roundOff);
    var discountTotal = Math.min(discount, preGstTotal);
    var netTotal = r2(Math.max(0, preGstTotal - discountTotal));
    var grandTotal = r2(netTotal + gstTotal + roundOff);
    created.forEach(function (entry) { entry.invGrandTotal = grandTotal; });
    var used = state.materialEntries.map(function (entry) { return entry.entryId; }).filter(function (id) { return !keep[String(id)]; });
    created.forEach(function (entry, index) {
      var existingId = ids[index];
      if (existingId && !used.some(function (id) { return String(id) === String(existingId); })) {
        entry.entryId = existingId;
      } else {
        entry.entryId = uniqueMaterialEntryId(used.concat(created.map(function (item) { return item.entryId; }).filter(Boolean)));
        entry.trackingId = '';
      }
      used.push(entry.entryId);
    });
    state.materialEntries = state.materialEntries.filter(function (entry) { return !keep[String(entry.entryId)]; }).concat(created);
    commit();
    derive();
    return Object.assign(materialResponse(created), {
      invNo: invNo, invDate: invDate, vendor: text(p.vendor), preGstTotal: preGstTotal,
      discountTotal: discountTotal, gstTotal: gstTotal, roundOff: roundOff, grandTotal: grandTotal
    });
  }

  function apiBackfillGmailGrn() {
    var state = readStore();
    var visited = [];
    var groups = [];
    state.materialEntries.forEach(function (entry, index) {
      if (!entry || visited[index]) return;
      var group = [];
      state.materialEntries.forEach(function (candidate, candidateIndex) {
        if (!visited[candidateIndex] &&
            normalizeType(candidate.confirmationType) === normalizeType(entry.confirmationType) &&
            sameMaterialGroup(candidate, entry)) {
          visited[candidateIndex] = true;
          group.push(candidate);
        }
      });
      groups.push(group);
    });
    var nextDc = Math.max(4999, num(state.counters.dcGrn));
    var nextInv = Math.max(4999, num(state.counters.invoiceGrn));
    var filled = 0;
    groups.forEach(function (group) {
      var existing = group.map(function (entry) { return text(entry.grnNo); }).filter(Boolean);
      var distinct = existing.filter(function (grn, index, list) { return list.indexOf(grn) === index; });
      if (distinct.length > 1) throw new Error('Cannot backfill confirmation with conflicting GRN numbers: ' + group.map(function (entry) { return entry.entryId; }).join(', ') + '.');
      var grnNo = distinct[0] || '';
      var isInvoice = group.length ? normalizeType(group[0].confirmationType) === 'INVOICE' : false;
      if (!grnNo) {
        var anchor = group[0];
        var date = isInvoice ? anchor.invDate : anchor.dcDate;
        if (!validIso(isoDate(date))) throw new Error('Cannot backfill GRN: confirmation ' + anchor.entryId + ' has no valid document date.');
        if (isInvoice) { nextInv = nextGrnCounter_(nextInv, false); grnNo = grnNoForCounter(isoDate(date), nextInv); }
        else { nextDc = nextGrnCounter_(nextDc, true); grnNo = grnNoForCounter(isoDate(date), nextDc); }
      } else {
        // ensure counter is not behind existing
        var parsed = Number(String(grnNo).split('-').pop());
        if (Number.isFinite(parsed)) {
          if (isInvoice) nextInv = Math.max(nextInv, parsed);
          else nextDc = Math.max(nextDc, parsed);
        }
      }
      group.forEach(function (entry) {
        if (text(entry.grnNo)) return;
        entry.grnNo = grnNo;
        filled += 1;
      });
    });
    if (filled) {
      state.counters.dcGrn = Math.max(num(state.counters.dcGrn), nextDc);
      state.counters.invoiceGrn = Math.max(num(state.counters.invoiceGrn), nextInv);
      state.counters.grn = Math.max(num(state.counters.grn), num(state.counters.dcGrn), num(state.counters.invoiceGrn));
      commit();
    }
    var result = { ok: true, filled: filled, message: 'Backfilled ' + filled + ' Gmail confirmation line(s).' };
    Logger.log(result.message);
    return result;
  }

  function apiFindMaterial(payload) {
    var raw = text(payload && payload.id !== undefined ? payload.id : payload).toUpperCase();
    if (!raw) throw new Error('Enter an Entry ID to find.');
    var matches = readStore().materialEntries.filter(function (entry) {
      return text(entry.entryId).toUpperCase() === raw;
    });
    if (!matches.length) throw new Error('No confirmation found for Entry ID ' + raw + '.');
    var anchor = matches[0];
    var group = readStore().materialEntries.filter(function (entry) {
      return normalizeType(entry.confirmationType) === normalizeType(anchor.confirmationType) && sameMaterialGroup(entry, anchor);
    }).sort(function (a, b) { return text(a.product).localeCompare(text(b.product)); });
    return Object.assign(materialResponse(group), {
      confirmationType: normalizeType(anchor.confirmationType),
      entryId: anchor.entryId,
      alreadyLinked: !!text(anchor.po),
      po: text(anchor.po)
    });
  }

  function linkMaterial(payload, type) {
    var state = readStore();
    var po = text(payload && payload.po);
    var mapping = Array.isArray(payload && payload.lines) ? payload.lines : [];
    if (!po) throw new Error('PO Number is required to link a confirmation.');
    if (!mapping.length) throw new Error('Choose a PO line for every confirmation line.');
    assertPoOpen(po);
    var lines = poLines(po);
    var byId = {};
    lines.forEach(function (line) { if (line.lineId) byId[line.lineId] = line; });

    var selected = mapping.map(function (item, index) {
      var id = text(item && item.entryId);
      var entry = state.materialEntries.filter(function (candidate) { return String(candidate.entryId) === id; })[0];
      if (!entry) throw new Error('Line ' + (index + 1) + ': confirmation was not found.');
      if (normalizeType(entry.confirmationType) !== type) throw new Error('Line ' + (index + 1) + ': wrong confirmation type.');
      if (text(entry.po)) throw new Error('Confirmation ' + entry.entryId + ' is already linked to PO ' + entry.po + '.');
      if (entry.processedOn || entry.appliedInvoiceId) throw new Error('Line ' + (index + 1) + ': confirmation is already processed.');
      return entry;
    });
    var anchor = selected[0];
    selected.forEach(function (entry) {
      if (!sameMaterialGroup(entry, anchor)) throw new Error('Every line must belong to the same confirmation.');
    });
    var group = state.materialEntries.filter(function (entry) {
      return normalizeType(entry.confirmationType) === type && !entry.processedOn && !entry.appliedInvoiceId && sameMaterialGroup(entry, anchor);
    });
    if (group.length !== selected.length) throw new Error('Link every line of this confirmation to a PO line.');
    validateMaterialPoLink(po, anchor.vendor);

    var seenLines = {};
    var linkUpdates = [];
    var arrivalIds = state.arrivals.map(function (arrival) { return arrival.id; });
    var dcArrivals = [];
    mapping.forEach(function (item, index) {
      var entry = selected[index];
      var lineId = text(item && item.lineId);
      var line = byId[lineId];
      if (!line) throw new Error('Line ' + (index + 1) + ': choose a valid PO line.');
      if (seenLines[lineId]) throw new Error('Line ' + (index + 1) + ': PO line appears more than once.');
      seenLines[lineId] = true;
      if (type === 'DC') {
        assertReceiptWithinPo(line, entry.recQty);
        if (!text(entry.grnNo)) throw new Error('Confirmation ' + entry.entryId + ' has no GRN. Backfill Gmail confirmation GRNs before linking.');
        if (!text(entry.dcNo) || !validIso(isoDate(entry.dcDate))) throw new Error('Confirmation ' + entry.entryId + ' must have a valid DC No. and DC Date before linking.');
        var lotNo = 'GMAIL-' + text(entry.entryId).replace(/[^a-zA-Z0-9_-]/g, '').slice(0, 40);
        var duplicateArrival = state.arrivals.some(function (arrival) {
          return dcKey(arrival.dcNo) === dcKey(entry.dcNo) &&
            text(arrival.lotNo).toLowerCase() === lotNo.toLowerCase() &&
            text(arrival.product).toLowerCase() === text(line.product).toLowerCase() &&
            String(arrival.linkedPo || '').toLowerCase() === po.toLowerCase();
        });
        if (duplicateArrival) throw new Error('Confirmation ' + entry.entryId + ' already has a DC receipt for PO ' + po + '.');
        dcArrivals.push({
          id: nextId('ARR-', arrivalIds, 4),
          product: line.product,
          dept: line.dept,
          category: line.category,
          recQty: r4(num(entry.recQty)),
          dcNo: text(entry.dcNo),
          dcDate: isoDate(entry.dcDate),
          vendor: text(entry.vendor) || line.vendor,
          linkedPo: po,
          linkedOn: stamp(),
          createdOn: stamp(),
          linkedLineId: line.lineId,
          linkMode: 'Gmail Confirmation',
          packSize: line.packSize,
          receiptStatus: 'Applied',
          receiptSource: 'Gmail Confirmation',
          appliedOn: stamp(),
          lotNo: lotNo,
          expiryDate: '',
          stockVerified: 'No',
          verifiedOn: '',
          dcRemarks: '',
          productRemarks: '',
          grnNo: text(entry.grnNo),
          roundOff: 0,
          dcTotal: r2(num(line.poTotal)),
          grandTotal: r2(num(line.poTotal))
        });
        arrivalIds.push(dcArrivals[dcArrivals.length - 1].id);
      } else {
        assertInvoiceWithinPo(line, entry.recQty,
          pendingInvoiceConfirmationQty(state, po, line.lineId, [entry.entryId]));
      }
      linkUpdates.push({ entry: entry, line: line, lineId: lineId });
    });
    linkUpdates.forEach(function (update) {
      var entry = update.entry;
      var line = update.line;
      entry.po = po;
      entry.lineId = update.lineId;
      entry.vendor = text(entry.vendor) || line.vendor;
      entry.status = 'Linked';
      if (type === 'DC') {
        entry.processedOn = stamp();
        entry.processedDcNo = text(entry.dcNo);
      }
      entry.updatedOn = stamp();
    });
    if (dcArrivals.length) state.arrivals = state.arrivals.concat(dcArrivals);
    commit();
    derive();
    var extra = type === 'DC'
      ? { po: po, dcNo: anchor.dcNo, dcDate: anchor.dcDate, vendor: anchor.vendor }
      : { po: po, invNo: anchor.invNo, invDate: anchor.invDate, vendor: anchor.vendor };
    var response = Object.assign(materialResponse(selected), extra);
    response.data = dataPatch();
    return response;
  }

  function apiLinkDc(payload) { return linkMaterial(payload, 'DC'); }
  function apiLinkInvoice(payload) { return linkMaterial(payload, 'INVOICE'); }

  function apiCreateInvoiceFromDc(payload) {
    var state = readStore();
    var ids = Array.isArray(payload && (payload.entryIds || payload.ids)) ? (payload.entryIds || payload.ids) : [];
    if (!ids.length) throw new Error('Choose at least one DC confirmation line.');
    var selected = ids.map(function (id) {
      var entry = state.materialEntries.filter(function (item) { return String(item.entryId) === String(id); })[0];
      if (!entry) throw new Error('DC confirmation ' + id + ' was not found.');
      if (normalizeType(entry.confirmationType) !== 'DC') throw new Error('Confirmation ' + id + ' is not a DC confirmation.');
      if (!entry.processedOn) throw new Error('DC confirmation ' + id + ' has not been applied to a PO yet.');
      if (!text(entry.po)) throw new Error('DC confirmation ' + id + ' is not linked to a PO.');
      return entry;
    });
    var anchor = selected[0];
    var po = text(anchor.po);
    selected.forEach(function (entry) {
      if (!sameMaterialGroup(entry, anchor) || String(entry.po).toLowerCase() !== po.toLowerCase()) {
        throw new Error('Every line must belong to the same applied DC confirmation and PO.');
      }
    });
    if (!text(anchor.dcNo)) throw new Error('The DC confirmation must have a DC number.');
    var lines = poLines(po);
    var usedNumbers = state.materialEntries.map(function (entry) { return entry.invNo || ''; })
      .concat(state.invoiceTransactions.map(function (invoice) { return invoice.invNo || ''; }));
    var invNo = nextId('INV-DC-', usedNumbers, 4);
    var invDate = isoDate(new Date());
    var gstMode = normalizeGstMode(payload && payload.gstMode);
    var linkedRoundOff = r2(selected.map(function (entry) { return num(entry.roundOff); }).filter(function (value) { return Math.abs(value) > EPS; })[0] || 0);
    var usedEntryIds = state.materialEntries.map(function (item) { return item.entryId; });
    var created = selected.map(function (entry) {
      var line = lines.filter(function (item) { return item.lineId === entry.lineId; })[0] ||
        lines.filter(function (item) { return text(item.product).toLowerCase() === text(entry.product).toLowerCase(); })[0];
      if (!line) throw new Error('No matching PO line was found for ' + entry.product + '.');
      assertInvoiceWithinPo(line, entry.recQty);
      var rate = num(line.poRate);
      var gst = num(line.poGst);
      var lineGstMode = normalizeGstMode((payload && payload.gstMode) || line.poGstMode || gstMode);
      var money = invoiceMoney(num(entry.recQty), rate, gst, 0, lineGstMode);
      var amount = money.preGst;
      var lineTaxType = text(anchor.taxType) === 'Inter-State' ? 'Inter-State' : 'Intra-State';
      var lineGstAmount = lineTaxType === 'Inter-State' ? r2(money.igst) : r2(money.cgst + money.sgst);
      var invoice = buildMaterialEntry(Object.assign({}, entry, {
        confirmationType: 'INVOICE', recQty: num(entry.recQty), po: po, lineId: line.lineId,
        invNo: invNo, invDate: invDate, invRate: rate, invGst: gst, invAmount: amount, gstMode: lineGstMode,
        invDiscount: money.discount, invNetAmount: money.net,
        invGstAmount: lineGstAmount, invTotal: r2(money.net + lineGstAmount),
        taxType: lineTaxType,
        roundOff: linkedRoundOff, processedOn: '', processedDcNo: '', appliedInvoiceId: ''
      }), null);
      invoice.entryId = uniqueMaterialEntryId(usedEntryIds);
      usedEntryIds.push(invoice.entryId);
      return invoice;
    });
    state.materialEntries = state.materialEntries.concat(created);
    commit();
    derive();
    return Object.assign(materialResponse(created), {
      po: po, invNo: invNo, invDate: invDate, vendor: anchor.vendor, sourceDcNo: anchor.dcNo
    });
  }

  var snapshotSheetMap = {
    PO_Lines: 'pos',
    Arrivals: 'arrivals',
    Mismatches: 'mismatches',
    Material_Entries: 'materialEntries',
    Invoice_Transactions: 'invoiceTransactions',
    Finance_Submissions: 'financeSubmissions'
  };
  var snapshotCounterKeys = ['poLine', 'grn', 'dcGrn', 'invoiceGrn', 'material', 'dcTracking', 'invTracking', 'invoiceDc'];
  var snapshotSchemaVersion = 1;
  var snapshotMaxBytes = 5 * 1024 * 1024;

  function makeJsonSnapshot(state) {
    var sheets = {};
    Object.keys(snapshotSheetMap).forEach(function (sheetName) {
      sheets[sheetName] = clone(state[snapshotSheetMap[sheetName]]);
    });
    return {
      schemaVersion: snapshotSchemaVersion,
      exportedAt: new Date().toISOString(),
      appVersion: '1.0.0',
      meta: { version: Number(state.version) || 1 },
      counters: clone(state.counters),
      sheets: sheets
    };
  }

  function prepareJsonSnapshot(snapshot) {
    var warnings = [];
    var errors = [];
    if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) {
      return { snapshot: snapshot, warnings: warnings, errors: ['The root must be a JSON object.'] };
    }

    var legacyCollections = Object.keys(snapshotSheetMap).map(function (name) { return snapshotSheetMap[name]; });
    var hasLegacyKey = Object.prototype.hasOwnProperty.call(snapshot, 'version') ||
      legacyCollections.some(function (name) { return Object.prototype.hasOwnProperty.call(snapshot, name); });
    if (!hasLegacyKey) {
      var current = clone(snapshot);
      var missingCurrentCounters = [];
      if (current.counters && typeof current.counters === 'object' && !Array.isArray(current.counters)) {
        ['dcGrn', 'invoiceGrn'].forEach(function (key) {
          if (!Object.prototype.hasOwnProperty.call(current.counters, key)) {
            current.counters[key] = Math.max(4999, Number(current.counters.grn) || 0);
            missingCurrentCounters.push(key);
          }
        });
      }
      if (missingCurrentCounters.length) {
        warnings.push('Current-format backup omitted newer counters: ' + missingCurrentCounters.join(', ') +
          '. They were initialized from the saved GRN counter.');
      }
      var importedEntries = current.sheets && current.sheets.Material_Entries;
      var removedDerivedFields = false;
      if (Array.isArray(importedEntries)) importedEntries.forEach(function (entry) {
        if (!entry || typeof entry !== 'object' || Array.isArray(entry)) return;
        ['chain', 'chainPath'].forEach(function (field) {
          if (Object.prototype.hasOwnProperty.call(entry, field)) {
            delete entry[field];
            removedDerivedFields = true;
          }
        });
      });
      if (removedDerivedFields) warnings.push('Removed response-only chain labels from Material_Entries; these are rebuilt from saved relationships.');
      return { snapshot: current, warnings: warnings, errors: errors };
    }

    var legacyAllowedKeys = ['version', 'counters'].concat(legacyCollections);
    Object.keys(snapshot).forEach(function (key) {
      if (legacyAllowedKeys.indexOf(key) < 0) errors.push('Unknown legacy root key: ' + key + '.');
    });
    if (typeof snapshot.version !== 'number' || !Number.isFinite(snapshot.version)) {
      errors.push('Legacy version must be a finite number.');
    }
    legacyCollections.forEach(function (name) {
      if (!Array.isArray(snapshot[name])) errors.push(name + ' must be an array.');
    });

    var sourceCounters = snapshot.counters;
    if (sourceCounters !== undefined && (!sourceCounters || typeof sourceCounters !== 'object' || Array.isArray(sourceCounters))) {
      errors.push('Legacy counters must be an object when supplied.');
      sourceCounters = {};
    }
    sourceCounters = sourceCounters || {};
    var counterAliases = {};
    Object.keys(SRM_COUNTER_KEYS).forEach(function (alias) {
      counterAliases[SRM_COUNTER_KEYS[alias][0]] = alias;
    });
    Object.keys(sourceCounters).forEach(function (key) {
      if (!snapshotCounterKeys.includes(key) && !Object.prototype.hasOwnProperty.call(counterAliases, key)) {
        errors.push('Unknown legacy counter: ' + key + '.');
      }
    });
    var counters = {};
    var missingCounters = [];
    snapshotCounterKeys.forEach(function (key) {
      var alias = counterAliases[key];
      var hasCanonical = Object.prototype.hasOwnProperty.call(sourceCounters, key);
      var hasAlias = alias && Object.prototype.hasOwnProperty.call(sourceCounters, alias);
      if (hasCanonical && hasAlias && Number(sourceCounters[key]) !== Number(sourceCounters[alias])) {
        errors.push('Conflicting legacy counter values for ' + key + '.');
        return;
      }
      var value = hasCanonical ? sourceCounters[key] : hasAlias ? sourceCounters[alias] : undefined;
      if (value === undefined || value === null || value === '') {
        missingCounters.push(key);
        if ((key === 'dcGrn' || key === 'invoiceGrn') && Number.isFinite(Number(counters.grn))) {
          counters[key] = Math.max(4999, Number(counters.grn));
        } else {
          var setting = alias && SRM_COUNTER_KEYS[alias];
          counters[key] = setting ? setting[1] : 0;
        }
      } else if (Number.isFinite(Number(value))) {
        counters[key] = Number(value);
      } else {
        errors.push('Legacy counter ' + key + ' must be a finite number.');
        counters[key] = 0;
      }
    });
    if (missingCounters.length) {
      warnings.push('Legacy backup omitted counters: ' + missingCounters.join(', ') +
        '. Safe defaults are used and raised to existing ID suffixes where supported.');
    }

    var sheets = {};
    Object.keys(snapshotSheetMap).forEach(function (sheetName) {
      sheets[sheetName] = Array.isArray(snapshot[snapshotSheetMap[sheetName]])
        ? clone(snapshot[snapshotSheetMap[sheetName]]) : [];
    });
    if (typeof snapshot.version === 'number' && Number.isFinite(snapshot.version)) {
      warnings.unshift('Legacy state backup converted using the existing SRM collection-to-sheet mappings; stored totals and record IDs are not recalculated.');
    }
    return {
      snapshot: {
        schemaVersion: snapshotSchemaVersion,
        exportedAt: new Date().toISOString(),
        appVersion: 'legacy-state-backup',
        meta: { version: Number(snapshot.version) || 1 },
        counters: counters,
        sheets: sheets
      },
      warnings: warnings,
      errors: errors
    };
  }

  function snapshotRelationshipWarnings(snapshot) {
    var warnings = [];
    var sheets = snapshot.sheets;
    var poLines = sheets.PO_Lines || [];
    var poNumbers = {};
    var lineIds = {};
    poLines.forEach(function (line) {
      var po = text(line.po).toLowerCase();
      var lineId = text(line.lineId);
      if (po) poNumbers[po] = true;
      if (lineId) lineIds[lineId] = po || true;
    });
    function checkLink(record, collection, index) {
      var po = text(record.po || record.linkedPo).toLowerCase();
      var lineId = text(record.lineId || record.linkedLineId);
      if (po && !poNumbers[po]) warnings.push(collection + '[' + index + '] references missing PO "' + (record.po || record.linkedPo) + '".');
      if (lineId && !lineIds[lineId]) warnings.push(collection + '[' + index + '] references missing line ID "' + lineId + '".');
      else if (lineId && po && lineIds[lineId] !== true && lineIds[lineId] !== po) warnings.push(collection + '[' + index + '] line ID "' + lineId + '" belongs to a different PO.');
    }
    (sheets.Arrivals || []).forEach(function (record, index) { checkLink(record, 'Arrivals', index); });
    (sheets.Material_Entries || []).forEach(function (record, index) { checkLink(record, 'Material_Entries', index); });
    (sheets.Invoice_Transactions || []).forEach(function (record, index) { checkLink(record, 'Invoice_Transactions', index); });
    var invoiceIds = {};
    (sheets.Invoice_Transactions || []).forEach(function (record) {
      var id = text(record.invoiceId);
      if (id) invoiceIds[id] = true;
    });
    (sheets.Material_Entries || []).forEach(function (record) {
      var id = text(record.appliedInvoiceId || record.invoiceId);
      if (id) invoiceIds[id] = true;
    });
    (sheets.Finance_Submissions || []).forEach(function (record, index) {
      var id = text(record.invoiceId);
      if (id && !invoiceIds[id]) warnings.push('Finance_Submissions[' + index + '] references missing invoice ID "' + id + '".');
    });
    return warnings.slice(0, 40);
  }

  function validateJsonSnapshot(snapshot) {
    var problems = [];
    if (!snapshot || typeof snapshot !== 'object' || Array.isArray(snapshot)) return ['The root must be a JSON object.'];
    var allowedKeys = ['schemaVersion', 'exportedAt', 'appVersion', 'meta', 'counters', 'sheets'];
    Object.keys(snapshot).forEach(function (key) { if (allowedKeys.indexOf(key) < 0) problems.push('Unknown root key: ' + key + '.'); });
    if (snapshot.schemaVersion !== snapshotSchemaVersion) problems.push('Unsupported schemaVersion; expected ' + snapshotSchemaVersion + '.');
    if (typeof snapshot.exportedAt !== 'string' || !Number.isFinite(Date.parse(snapshot.exportedAt))) problems.push('exportedAt must be a valid date string.');
    if (typeof snapshot.appVersion !== 'string' || !snapshot.appVersion) problems.push('appVersion must be a non-empty string.');
    if (!snapshot.meta || typeof snapshot.meta !== 'object' || Array.isArray(snapshot.meta) || typeof snapshot.meta.version !== 'number' || !Number.isFinite(snapshot.meta.version)) problems.push('meta.version must be a number.');
    if (!snapshot.counters || typeof snapshot.counters !== 'object' || Array.isArray(snapshot.counters)) problems.push('counters must be an object.');
    else {
      Object.keys(snapshot.counters).forEach(function (key) {
        if (snapshotCounterKeys.indexOf(key) < 0) problems.push('Unknown counter key: ' + key + '.');
      });
      snapshotCounterKeys.forEach(function (key) {
        if (typeof snapshot.counters[key] !== 'number' || !Number.isFinite(snapshot.counters[key])) problems.push('counters.' + key + ' must be a finite number.');
      });
    }
    if (!snapshot.sheets || typeof snapshot.sheets !== 'object' || Array.isArray(snapshot.sheets)) {
      problems.push('sheets must be an object.');
    } else {
      Object.keys(snapshot.sheets).forEach(function (name) {
        if (!Object.prototype.hasOwnProperty.call(snapshotSheetMap, name)) problems.push('Unknown sheet name: ' + name + '.');
      });
      Object.keys(snapshotSheetMap).forEach(function (name) {
        var rows = snapshot.sheets[name];
        if (!Array.isArray(rows)) { problems.push('sheets.' + name + ' must be an array.'); return; }
        var fieldTypes = {};
        (SRM_TABLE_DEFS[name] || []).forEach(function (column) { fieldTypes[column[1]] = column[2]; });
        rows.forEach(function (row, index) {
          if (!row || typeof row !== 'object' || Array.isArray(row)) {
            problems.push('sheets.' + name + '[' + index + '] must be an object.');
            return;
          }
          Object.keys(row).forEach(function (field) {
            var value = row[field];
            var fieldType = fieldTypes[field];
            if (!fieldType) {
              problems.push('sheets.' + name + '[' + index + '].' + field + ' is not defined by the Google Sheets schema.');
            } else if (fieldType === 'list' && value !== null && value !== '' &&
                (!Array.isArray(value) || value.some(function (item) { return typeof item !== 'string'; }))) {
              problems.push('sheets.' + name + '[' + index + '].' + field + ' must be an array of strings.');
            } else if (fieldType !== 'list' && value !== null && value !== '' &&
                ['string', 'number', 'boolean'].indexOf(typeof value) < 0) {
              problems.push('sheets.' + name + '[' + index + '].' + field + ' must be a scalar value.');
            } else if (typeof value === 'number' && !Number.isFinite(value)) {
              problems.push('sheets.' + name + '[' + index + '].' + field + ' must be finite.');
            } else if (fieldType === 'boolean' && value !== null && value !== '' && typeof value !== 'boolean') {
              problems.push('sheets.' + name + '[' + index + '].' + field + ' must be a boolean.');
            } else if (fieldType === 'date' || fieldType === 'datetime') {
              if (value !== null && value !== '' && typeof value !== 'string') problems.push('sheets.' + name + '[' + index + '].' + field + ' must be a date string or blank.');
            } else if (fieldType === 'number' && value !== null && value !== '' && typeof value !== 'number') {
              problems.push('sheets.' + name + '[' + index + '].' + field + ' must be a number or blank.');
            } else if (fieldType === 'text' && value !== null && value !== '' && !['string', 'number', 'boolean'].includes(typeof value)) {
              problems.push('sheets.' + name + '[' + index + '].' + field + ' must be text or blank.');
            }
          });
        });
        if (name === 'Material_Entries') {
          var entryIds = {};
          rows.forEach(function (row, index) {
            if (!row || typeof row !== 'object' || Array.isArray(row)) return;
            var id = text(row.entryId).toUpperCase();
            if (id && entryIds[id]) problems.push('Duplicate Material_Entries entryId: ' + id + ' (row ' + (index + 1) + ').');
            if (id) entryIds[id] = true;
          });
        }
      });
    }
    return problems;
  }

  function sanitizeSnapshotValue(value) {
    if (Array.isArray(value)) return value.map(sanitizeSnapshotValue);
    if (value && typeof value === 'object') {
      var safe = {};
      Object.keys(value).forEach(function (key) { safe[key] = sanitizeSnapshotValue(value[key]); });
      return safe;
    }
    if (typeof value === 'string' && /^[=+\-@]/.test(value)) return srmFormulaSafe_(value);
    return value;
  }

  function snapshotToState(snapshot) {
    var state = { version: snapshot.meta.version || 1, counters: clone(snapshot.counters) };
    Object.keys(snapshotSheetMap).forEach(function (sheetName) {
      state[snapshotSheetMap[sheetName]] = sanitizeSnapshotValue(snapshot.sheets[sheetName]);
    });
    return normalizeState(state);
  }

  function reconcileImportedCounters(state) {
    function maxSuffix(values, pattern) {
      return values.reduce(function (max, value) {
        var match = String(value || '').match(pattern);
        return match ? Math.max(max, Number(match[1])) : max;
      }, 0);
    }
    state.counters.grn = Math.max(4999, Number(state.counters.grn) || 0,
      maxSuffix(state.arrivals.concat(state.invoiceTransactions, state.materialEntries).map(function (row) { return row.grnNo; })
        .concat(state.invoiceTransactions.map(function (row) { return row.grn; })), /-(\d+)$/));
    state.counters.dcGrn = Math.max(4999, Number(state.counters.dcGrn) || 0, state.counters.grn);
    state.counters.invoiceGrn = Math.max(4999, Number(state.counters.invoiceGrn) || 0, state.counters.grn);
    state.counters.poLine = Math.max(Number(state.counters.poLine) || 0,
      maxSuffix(state.pos.map(function (row) { return row.lineId; }), /^PL-(\d+)$/));
    state.counters.material = Math.max(Number(state.counters.material) || 0,
      maxSuffix(state.materialEntries.map(function (row) { return row.entryId; }), /^ME-(\d+)$/));
    state.counters.invoiceDc = Math.max(Number(state.counters.invoiceDc) || 0,
      maxSuffix(state.materialEntries.map(function (row) { return row.invNo; }), /^INV-DC-(\d+)$/));
    return state;
  }

  function snapshotCounts(snapshot) {
    var sheets = snapshot.sheets;
    var poNumbers = {};
    var dcNumbers = {};
    var invoiceIds = {};
    sheets.PO_Lines.forEach(function (row) { if (text(row.po)) poNumbers[text(row.po)] = true; });
    sheets.Arrivals.forEach(function (row) { if (text(row.dcNo)) dcNumbers[text(row.dcNo)] = true; });
    sheets.Invoice_Transactions.forEach(function (row) { if (text(row.invoiceId)) invoiceIds[text(row.invoiceId)] = true; });
    return {
      pos: Object.keys(poNumbers).length,
      lines: sheets.PO_Lines.length,
      arrivals: sheets.Arrivals.length,
      dcs: Object.keys(dcNumbers).length,
      invoices: Object.keys(invoiceIds).length,
      confirmations: sheets.Material_Entries.length,
      mismatches: sheets.Mismatches.length,
      finance: sheets.Finance_Submissions.length
    };
  }

  function apiGetJsonBackup() {
    var snapshot = makeJsonSnapshot(readStore());
    var json = JSON.stringify(snapshot, null, 2);
    var size = Utilities.newBlob(json).getBytes().length;
    if (size > snapshotMaxBytes) {
      var timestamp = Utilities.formatDate(new Date(), SRM_TIME_ZONE, 'yyyy-MM-dd-HHmm');
      var file = srmBackupFolder_(srmGetSpreadsheet_()).createFile('srm-export-' + timestamp + '.json', json, MimeType.JSON);
      return { ok: true, driveUrl: file.getUrl(), name: file.getName(), counts: snapshotCounts(snapshot) };
    }
    return { ok: true, snapshot: snapshot, counts: snapshotCounts(snapshot) };
  }

  function prepareJsonBackupPayload(payload) {
    if (payload === undefined || payload === null) throw new Error('Import rejected: a JSON backup is required.');
    var source = payload;
    if (typeof payload === 'string') {
      if (Utilities.newBlob(payload).getBytes().length > snapshotMaxBytes) throw new Error('Import rejected: file exceeds the 5 MB limit.');
      try { source = JSON.parse(payload); }
      catch (error) { throw new Error('Import rejected: invalid JSON.'); }
    }
    var serialized = JSON.stringify(source);
    if (typeof serialized !== 'string') throw new Error('Import rejected: the JSON backup could not be serialized.');
    if (Utilities.newBlob(serialized).getBytes().length > snapshotMaxBytes) throw new Error('Import rejected: file exceeds the 5 MB limit.');
    var migration = prepareJsonSnapshot(source);
    var problems = migration.errors.concat(validateJsonSnapshot(migration.snapshot));
    var warnings = migration.warnings.slice();
    if (!problems.length) warnings = warnings.concat(snapshotRelationshipWarnings(migration.snapshot));
    return { snapshot: migration.snapshot, errors: problems.slice(0, 40), warnings: warnings.slice(0, 40) };
  }

  function apiPreviewJsonBackup(payload) {
    try {
      var prepared = prepareJsonBackupPayload(payload);
      if (prepared.errors.length) return { ok: false, errors: prepared.errors, warnings: prepared.warnings };
      return {
        ok: true,
        snapshot: prepared.snapshot,
        counts: snapshotCounts(prepared.snapshot),
        warnings: prepared.warnings
      };
    } catch (error) {
      return { ok: false, errors: [error && error.message ? error.message : String(error)], warnings: [] };
    }
  }

  function apiImportJsonBackup(payload) {
    var prepared = prepareJsonBackupPayload(payload);
    if (prepared.errors.length) throw new Error('Import rejected:\n- ' + prepared.errors.join('\n- '));
    var snapshot = prepared.snapshot;
    var previous = clone(readStore());
    var replacement = reconcileImportedCounters(snapshotToState(snapshot));
    var spreadsheet = srmGetSpreadsheet_();
    var timestamp = Utilities.formatDate(new Date(), SRM_TIME_ZONE, 'yyyyMMdd-HHmmss');
    var folder = srmBackupFolder_(spreadsheet);
    var spreadsheetBackup;
    var jsonBackup;
    try {
      spreadsheetBackup = DriveApp.getFileById(spreadsheet.getId()).makeCopy('SRM import backup ' + timestamp, folder);
      jsonBackup = folder.createFile('srm-data-backup-' + timestamp + '.json', JSON.stringify(previous, null, 2), MimeType.JSON);
    } catch (backupError) {
      throw new Error('Automatic backup failed; import aborted. ' + (backupError && backupError.message ? backupError.message : backupError));
    }
    try {
      srmWriteState_(spreadsheet, replacement);
      srmWriteJsonBackup_(spreadsheet, replacement);
      memoryStore = replacement;
      appDataCache = null;
      SRM_PENDING_STATE = null;
      srmInvalidateCache_();
    } catch (importError) {
      var rollbackError = null;
      try {
        srmWriteState_(spreadsheet, previous);
        srmWriteJsonBackup_(spreadsheet, previous);
        memoryStore = previous;
        SRM_PENDING_STATE = null;
      } catch (error) { rollbackError = error; }
      if (rollbackError) {
        throw new Error('Import failed and rollback could not complete. Drive backup: ' + jsonBackup.getUrl() + '. ' + (rollbackError.message || rollbackError));
      }
      throw new Error('Import failed; existing data was restored. ' + (importError && importError.message ? importError.message : importError));
    }
    derive();
    return {
      ok: true,
      replaceAll: true,
      backupName: jsonBackup.getName(),
      backupUrl: jsonBackup.getUrl(),
      spreadsheetBackupUrl: spreadsheetBackup.getUrl(),
      counts: snapshotCounts(snapshot),
      warnings: prepared.warnings,
      data: dataPatch()
    };
  }

  function apiSetup() {
    var spreadsheet = srmGetSpreadsheet_();
    srmEnsureTabularSheets_(spreadsheet);
    return spreadsheet.getUrl();
  }

  function apiRestoreState(state) {
    memoryStore = normalizeState(state);
    appDataCache = null;
    SRM_PENDING_STATE = memoryStore;
  }

  var api = {
    getAppData: apiGetAppData,
    getInvoiceRecordsForPo: apiGetInvoiceRecords,
    savePOWithLines: apiSavePo,
    savePOWithGmailLink: apiSavePoWithGmailLink,
    deletePO: apiDeletePo,
    verifyStock: apiVerifyStock,
    saveDCEntries: apiSaveDcEntries,
    saveMaterialEntry: apiSaveMaterialEntry,
    saveMaterialEntries: apiSaveMaterialEntries,
    updateMaterialEntry: apiUpdateMaterialEntry,
    saveGmailInvoiceConfirmation: apiSaveGmailInvoice,
    updateGmailInvoiceConfirmation: apiUpdateGmailInvoiceConfirmation,
    backfillGmailGrn: apiBackfillGmailGrn,
    findMaterialConfirmationById: apiFindMaterial,
    linkMaterialDcConfirmationToPo: apiLinkDc,
    linkGmailInvoiceConfirmationToPo: apiLinkInvoice,
    createInvoiceConfirmationFromDc: apiCreateInvoiceFromDc,
    saveInvoiceForPo: apiSaveInvoice,
    getOpenDcsForPo: apiGetOpenDcs,
    getDCPendingInvoiceQueue: apiGetDCPendingInvoiceQueue,
    getFinanceSubmissionQueue: apiGetFinanceQueue,
    getFinanceSubmissionDetails: apiGetFinanceDetails,
    saveFinanceSubmission: apiSaveFinance,
    saveMismatch: apiSaveMismatch,
    getJsonBackup: apiGetJsonBackup,
    previewJsonBackup: apiPreviewJsonBackup,
    importJsonBackup: apiImportJsonBackup,
    backupToDrive: backupToDrive_,
    installBackupTrigger: installBackupTrigger_,
    resetAllDataOnce: resetAllDataOnce_,
    _setup: apiSetup,
    _snapshotState: apiSnapshotState,
    _restoreState: apiRestoreState
  };

  window.SRMLocalServer = api;
  SRM_API = api;
})();


var SRM_SESSION_PREFIX = 'srm-sess.';
var SRM_SESSION_TTL_SECONDS = 21600;
var SRM_LOGIN_ATTEMPT_TTL_SECONDS = 900;
var SRM_LOGIN_MAX_ATTEMPTS = 8;
var SRM_AUTH_PROFILES_ = [
  { department: 'Store', role: 'store', canEdit: true, emailProperty: 'SRM_STORE_EMAIL', passwordProperty: 'SRM_STORE_PASSWORD' },
  { department: 'Purchase', role: 'purchase', canEdit: false, emailProperty: 'SRM_PURCHASE_EMAIL', passwordProperty: 'SRM_PURCHASE_PASSWORD' },
  { department: 'Finance', role: 'finance', canEdit: false, emailProperty: 'SRM_FINANCE_EMAIL', passwordProperty: 'SRM_FINANCE_PASSWORD' }
];
var SRM_EMAIL_PATTERN_ = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
var SRM_STORE_CONFIG_ERROR_ = 'Configure SRM_STORE_EMAIL and SRM_STORE_PASSWORD in Script Properties before signing in.';

function srmDepartmentConfig_() {
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('SRM_DEPARTMENTS');
  var overrides = {};
  if (raw) {
    try {
      var parsed = JSON.parse(raw);
      if (!Array.isArray(parsed) || !parsed.length) {
        throw new Error('SRM_DEPARTMENTS must contain at least the Store department.');
      }
      parsed.forEach(function (entry) {
        var department = String(entry && entry.department || '').trim().toLowerCase();
        if (!SRM_AUTH_PROFILES_.some(function (profile) { return profile.department.toLowerCase() === department; }) || overrides[department]) {
          throw new Error('SRM_DEPARTMENTS may contain each supported department only once.');
        }
        overrides[department] = entry;
      });
    } catch (error) {
      throw new Error('Invalid SRM_DEPARTMENTS Script Property. ' + (error && error.message ? error.message : error));
    }
  }
  var users = [];
  var emails = {};
  SRM_AUTH_PROFILES_.forEach(function (profile) {
    var override = overrides[profile.department.toLowerCase()] || {};
    var email = String(props.getProperty(profile.emailProperty) || override.email || '').trim().toLowerCase();
    var password = String(props.getProperty(profile.passwordProperty) || override.password || '');
    if (!email && !password) return;
    if (!SRM_EMAIL_PATTERN_.test(email) || !password) {
      if (profile.department === 'Store') throw new Error(SRM_STORE_CONFIG_ERROR_);
      return;
    }
    if (emails[email]) throw new Error('Each department must use a unique email ID.');
    emails[email] = true;
    users.push({
      email: email,
      password: password,
      department: profile.department,
      role: profile.role,
      canEdit: profile.canEdit
    });
  });
  if (!users.some(function (user) { return user.department === 'Store'; })) throw new Error(SRM_STORE_CONFIG_ERROR_);
  return users;
}

function srmSessionCacheKey_(token) {
  return 'SRM_SESSION_' + String(token || '');
}

function srmLoginAttemptCacheKey_(email) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(email || ''));
  var digest = bytes.map(function (byte) {
    return ('0' + ((byte + 256) % 256).toString(16)).slice(-2);
  }).join('');
  return 'SRM_LOGIN_ATTEMPT_' + digest;
}

function srmLogin_(email, password) {
  var cleanEmail = String(email || '').trim().toLowerCase();
  var pass = String(password === null || password === undefined ? '' : password);
  if (!cleanEmail || !pass) return { ok: false, error: 'Enter your Gmail ID and password.' };
  var cache = CacheService.getScriptCache();
  var attemptKey = srmLoginAttemptCacheKey_(cleanEmail);
  var attempts = Number(cache.get(attemptKey)) || 0;
  if (attempts >= SRM_LOGIN_MAX_ATTEMPTS) {
    return { ok: false, error: 'Too many sign-in attempts. Try again in 15 minutes.' };
  }
  var match = null;
  srmDepartmentConfig_().some(function (entry) {
    if (entry.email === cleanEmail && entry.password === pass) { match = entry; return true; }
    return false;
  });
  if (!match) {
    cache.put(attemptKey, String(attempts + 1), SRM_LOGIN_ATTEMPT_TTL_SECONDS);
    return { ok: false, error: 'Incorrect Gmail ID or password.' };
  }
  cache.remove(attemptKey);
  var token = SRM_SESSION_PREFIX + Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  var session = {
    email: match.email,
    department: match.department,
    role: match.role,
    canEdit: !!match.canEdit,
    expires: Date.now() + SRM_SESSION_TTL_SECONDS * 1000
  };
  cache.put(srmSessionCacheKey_(token), JSON.stringify(session), SRM_SESSION_TTL_SECONDS);
  return { ok: true, token: token, email: match.email, department: match.department, role: match.role, canEdit: !!match.canEdit };
}

function srmLogout_(token) {
  var key = String(token || '');
  if (key.indexOf(SRM_SESSION_PREFIX) === 0) CacheService.getScriptCache().remove(srmSessionCacheKey_(key));
  return { ok: true };
}

function srmSessionFor_(token) {
  var key = String(token || '');
  if (key.indexOf(SRM_SESSION_PREFIX) !== 0) return null;
  var raw = CacheService.getScriptCache().get(srmSessionCacheKey_(key));
  if (!raw) return null;
  var session;
  try { session = JSON.parse(raw); }
  catch (error) { return null; }
  if (!session || Number(session.expires) <= Date.now()) return null;
  return session;
}

function srmCallServer_(name, args) {
var callArgs = Array.prototype.slice.call(args || []);
var sessionToken = '';
if (callArgs.length) {
  var lastArg = callArgs[callArgs.length - 1];
  if (typeof lastArg === 'string' && lastArg.indexOf(SRM_SESSION_PREFIX) === 0) sessionToken = callArgs.pop();
}
if (name === 'login') return srmLogin_(callArgs[0], callArgs[1]);
if (name === 'logout') return srmLogout_(sessionToken || callArgs[0]);
if (name === '_setup') {
  if (!SRM_API) throw new Error('SRM backend is not initialized.');
  return SRM_API._setup.apply(SRM_API, callArgs);
}
var readOnly = ['getAppData', 'getInvoiceRecordsForPo', 'findMaterialConfirmationById', 'getOpenDcsForPo', 'getDCPendingInvoiceQueue', 'getFinanceSubmissionQueue', 'getFinanceSubmissionDetails', 'getJsonBackup', 'previewJsonBackup'].indexOf(name) >= 0;
var session = srmSessionFor_(sessionToken);
if (!session) throw new Error('Your session has expired. Sign in again to continue.');
if (!readOnly) {
  if (session.department !== 'Store' || session.role !== 'store' || !session.canEdit) {
    throw new Error('View-only access: only the Store department can make changes.');
  }
}
var lock = LockService.getScriptLock();
var lockAcquired = false;
var cacheableFinanceRead = name === 'getFinanceSubmissionQueue';
var mutationOwnsLock = name === 'resetAllDataOnce';
if (readOnly) {
  lockAcquired = false;
} else if (!cacheableFinanceRead && !mutationOwnsLock) {
  try {
    lock.waitLock(20000);
    lockAcquired = true;
  } catch (error) {
    return { ok: false, error: 'System busy, please retry' };
  }
}
var transactionSnapshot = null;
SRM_GRN_SNAPSHOT = null;
SRM_ROLLBACK_STATE = null;
SRM_LAST_WARNING = '';
try {
if (!SRM_API) throw new Error('SRM backend is not initialized.');
if (!readOnly) {
  SRM_ROLLBACK_STATE = SRM_API._snapshotState();
  if (name === 'savePOWithLines' || name === 'savePOWithGmailLink') {
    transactionSnapshot = JSON.parse(JSON.stringify(SRM_ROLLBACK_STATE));
  }
}
var fn = SRM_API[name];
if (typeof fn !== 'function') throw new Error('Apps Script function "' + name + '" is unavailable.');
var result = fn.apply(SRM_API, callArgs);
if (readOnly) SRM_PENDING_STATE = null;
else srmFlushPendingState_();
var poGstAudit = result && result._poGstAudit;
if (result && Object.prototype.hasOwnProperty.call(result, '_poGstAudit')) delete result._poGstAudit;
if (poGstAudit) {
  poGstAudit.actor = session.email;
  try {
    srmAppendPoGstAudit_(poGstAudit);
  } catch (auditError) {
    throw new Error('PO data was saved to Google Sheets, but the GST audit log could not be written. ' +
      (auditError && auditError.message ? auditError.message : auditError));
  }
}
if (SRM_LAST_WARNING && result && typeof result === 'object' && !Array.isArray(result)) result.warning = SRM_LAST_WARNING;
return result;
} catch (error) {
  if (transactionSnapshot) {
    try {
      if (!SRM_API || typeof SRM_API._restoreState !== 'function') throw new Error('PO rollback handler is unavailable.');
      var failedState = SRM_PENDING_STATE;
      SRM_API._restoreState(transactionSnapshot);
      SRM_ROLLBACK_STATE = failedState || null;
      srmFlushPendingState_();
    } catch (rollbackError) {
      throw new Error('PO save failed and rollback could not complete. ' + (rollbackError && rollbackError.message ? rollbackError.message : rollbackError));
    }
  }
  if (SRM_GRN_SNAPSHOT !== null && SRM_ROLLBACK_STATE && SRM_ROLLBACK_STATE.counters) {
    var snap = SRM_GRN_SNAPSHOT;
    if (typeof snap === 'object' && snap !== null) {
      if (Number.isFinite(Number(snap.grn))) SRM_ROLLBACK_STATE.counters.grn = Number(snap.grn);
      if (Number.isFinite(Number(snap.dcGrn))) SRM_ROLLBACK_STATE.counters.dcGrn = Number(snap.dcGrn);
      if (Number.isFinite(Number(snap.invoiceGrn))) SRM_ROLLBACK_STATE.counters.invoiceGrn = Number(snap.invoiceGrn);
    } else if (Number.isFinite(Number(snap))) {
      SRM_ROLLBACK_STATE.counters.grn = Number(snap);
    }
    try {
      srmWriteState_(srmGetSpreadsheet_(), SRM_ROLLBACK_STATE);
      SRM_PENDING_STATE = null;
    } catch (rollbackError) {
      throw new Error('The request failed and rollback could not be written to Google Sheets: ' +
        (rollbackError && rollbackError.message ? rollbackError.message : rollbackError));
    }
  }
  throw error;
} finally {
if (lockAcquired) lock.releaseLock();
}
}

function getAppData() { return srmCallServer_('getAppData', arguments); }
function getInvoiceRecordsForPo(po) { return srmCallServer_('getInvoiceRecordsForPo', arguments); }
function savePOWithLines(payload) { return srmCallServer_('savePOWithLines', arguments); }
function savePOWithGmailLink(payload) { return srmCallServer_('savePOWithGmailLink', arguments); }
function deletePO(poNumber) { return srmCallServer_('deletePO', arguments); }
function verifyStock(arrivalId) { return srmCallServer_('verifyStock', arguments); }
function saveDCEntries(payload) { return srmCallServer_('saveDCEntries', arguments); }
function saveMaterialEntry(payload) { return srmCallServer_('saveMaterialEntry', arguments); }
function saveMaterialEntries(payload) { return srmCallServer_('saveMaterialEntries', arguments); }
function updateMaterialEntry(payload) { return srmCallServer_('updateMaterialEntry', arguments); }
function saveGmailInvoiceConfirmation(payload) { return srmCallServer_('saveGmailInvoiceConfirmation', arguments); }
function updateGmailInvoiceConfirmation(payload) { return srmCallServer_('updateGmailInvoiceConfirmation', arguments); }
function backfillGmailGrn() { return srmCallServer_('backfillGmailGrn', arguments); }
function findMaterialConfirmationById(payloadOrId) { return srmCallServer_('findMaterialConfirmationById', arguments); }
function linkMaterialDcConfirmationToPo(payload) { return srmCallServer_('linkMaterialDcConfirmationToPo', arguments); }
function linkGmailInvoiceConfirmationToPo(payload) { return srmCallServer_('linkGmailInvoiceConfirmationToPo', arguments); }
function createInvoiceConfirmationFromDc(payload) { return srmCallServer_('createInvoiceConfirmationFromDc', arguments); }
function saveInvoiceForPo(payload) { return srmCallServer_('saveInvoiceForPo', arguments); }
function getOpenDcsForPo(po) { return srmCallServer_('getOpenDcsForPo', arguments); }
function getDCPendingInvoiceQueue(filters) { return srmCallServer_('getDCPendingInvoiceQueue', arguments); }
function getFinanceSubmissionQueue() { return srmCallServer_('getFinanceSubmissionQueue', arguments); }
function getFinanceSubmissionDetails(invoiceId) { return srmCallServer_('getFinanceSubmissionDetails', arguments); }
function saveFinanceSubmission(payload) { return srmCallServer_('saveFinanceSubmission', arguments); }
function saveMismatch(payload) { return srmCallServer_('saveMismatch', arguments); }
function getJsonBackup() { return srmCallServer_('getJsonBackup', arguments); }
function previewJsonBackup(payload) { return srmCallServer_('previewJsonBackup', arguments); }
function importJsonBackup(payload) { return srmCallServer_('importJsonBackup', arguments); }
function backupToDrive() { return srmCallServer_('backupToDrive', arguments); }
function installBackupTrigger() { return srmCallServer_('installBackupTrigger', arguments); }
function resetAllDataOnce() { return srmCallServer_('resetAllDataOnce', arguments); }
function login(email, password) { return srmCallServer_('login', arguments); }
function logout(token) { return srmCallServer_('logout', arguments); }

function doGet() {
  try {
    return HtmlService.createHtmlOutputFromFile('AppsScriptUI')
      .setTitle('SRM – Purchase & Store Management System')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (error) {
    var message = String(error && error.message ? error.message : error).replace(/[<>&"]/g, '');
    return HtmlService.createHtmlOutput('<p style="font-family:sans-serif;padding:24px">SRM could not start: ' + message + '</p>')
      .setTitle('SRM – Startup Error');
  }
}

function setup() {
  return srmCallServer_('_setup', arguments);
}
