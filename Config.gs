/**
 * CONFIG.GS
 * GRAHAK APP — FMCG Grocery / Super Mart POS, Billing & Inventory Management
 * -----------------------------------------------------------------------
 * No login, no subscription/plan tiers — single store, direct access.
 * This file is the single source of truth for sheet names, headers,
 * and shared helper functions used by every other module.
 */

const SS = SpreadsheetApp.getActiveSpreadsheet();
const SCRIPT_PROPERTY = PropertiesService.getScriptProperties();

const APP_NAME = 'Grahak App';

// ── Sheet names ──────────────────────────────────────────
const SHEETS = {
  PARTIES:         'Parties',
  ITEMS:           'Items',
  SALE_BILLS:      'Sale_Bills',
  SALE_ITEMS:      'Sale_Bill_Items',
  PURCHASE_BILLS:  'Purchase_Bills',
  PURCHASE_ITEMS:  'Purchase_Bill_Items',
  PAYMENTS_IN:     'Payments_In',
  PAYMENTS_OUT:    'Payments_Out',
  LEDGER:          'Ledger',
  ACTIVITY_LOGS:   'Activity_Logs',
  SETTINGS:        'Settings'
};

// ── Column headers for each sheet (order matters) ───────
const SHEET_HEADERS = {
  Parties: [
    'PartyID','Name','Type','Phone','Email','Address','City','State','Pincode',
    'GSTNumber','OpeningBalance','Balance','CreditLimit','CreditDays','Status','CreatedDate'
  ],
  Items: [
    'ItemID','Name','Category','Barcode','HSN','BaseUnit','SecondaryUnit','ConversionFactor',
    'PurchasePrice','SellingPrice','MRP','GSTRate','OpeningStock','CurrentStock',
    'ReorderLevel','Status','CreatedDate'
  ],
  Sale_Bills: [
    'SaleID','BillNumber','PartyID','PartyName','Date','SubTotal','DiscountAmount',
    'CGST','SGST','IGST','TotalAmount','PaidAmount','BalanceAmount','PaymentMode',
    'Status','CreatedDate'
  ],
  Sale_Bill_Items: [
    'LineID','SaleID','ItemID','ItemName','Qty','Unit','BaseQty','Rate',
    'DiscountPct','GSTRate','Amount'
  ],
  Purchase_Bills: [
    'PurchaseID','BillNumber','PartyID','PartyName','Date','SubTotal','DiscountAmount',
    'CGST','SGST','IGST','TotalAmount','PaidAmount','BalanceAmount','PaymentMode',
    'Status','CreatedDate'
  ],
  Purchase_Bill_Items: [
    'LineID','PurchaseID','ItemID','ItemName','Qty','Unit','BaseQty','Rate',
    'DiscountPct','GSTRate','Amount'
  ],
  Payments_In: [
    'PaymentID','PartyID','PartyName','Amount','Mode','Reference','Date',
    'LinkedBillID','Notes','CreatedDate'
  ],
  Payments_Out: [
    'PaymentID','PartyID','PartyName','Amount','Mode','Reference','Date',
    'LinkedBillID','Notes','CreatedDate'
  ],
  Ledger: [
    'LedgerID','PartyID','Debit','Credit','Date','Description','Reference','CreatedDate'
  ],
  Activity_Logs: [
    'LogID','Action','Details','Timestamp'
  ],
  Settings: [
    'Key','Value','Description'
  ]
};

const DEFAULT_SETTINGS = [
  ['STORE_NAME',       'My Super Mart',  'Name printed on bills'],
  ['STORE_ADDRESS',    '',               'Address printed on bills'],
  ['STORE_GSTIN',      '',               'Store GST number'],
  ['STORE_PHONE',      '',               'Store contact number'],
  ['STORE_LOGO_URL',   '',               'Logo URL for PDF bills'],
  ['OWNER_NAME',       '',               'Owner/Manager name'],
  ['DEFAULT_GST_RATE', '5',              'Default GST % applied to new items'],
  ['GST_SPLIT_MODE',   'CGST_SGST',      'CGST_SGST or IGST — how GST is split on bills'],
  ['LOW_STOCK_ALERT',  '5',              'Default reorder level suggestion'],
  ['BILL_FOOTER_TEXT', 'Thank you for your business!', 'Footer message on bills']
];

// ── Sheet setup / self-heal ──────────────────────────────
/**
 * Ensures every required sheet exists with the correct header row.
 * Safe to call on every request — cheap no-op once sheets exist.
 */
function ensureSheets_() {
  Object.keys(SHEET_HEADERS).forEach(function (sheetName) {
    var sheet = SS.getSheetByName(sheetName);
    if (!sheet) {
      sheet = SS.insertSheet(sheetName);
      sheet.appendRow(SHEET_HEADERS[sheetName]);
      sheet.setFrozenRows(1);
      sheet.getRange(1, 1, 1, SHEET_HEADERS[sheetName].length).setFontWeight('bold');
    } else if (sheet.getLastRow() === 0) {
      sheet.appendRow(SHEET_HEADERS[sheetName]);
      sheet.setFrozenRows(1);
    }
  });

  // Remove the default "Sheet1" if it's still empty and unused
  var def = SS.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && SS.getSheets().length > 1) {
    SS.deleteSheet(def);
  }

  // Seed default settings once
  var settingsSheet = SS.getSheetByName(SHEETS.SETTINGS);
  if (settingsSheet.getLastRow() <= 1) {
    DEFAULT_SETTINGS.forEach(function (row) { settingsSheet.appendRow(row); });
  }
}

// ── ID / number generators ───────────────────────────────
function generateUniqueId(prefix) {
  return prefix + '-' + Date.now() + '-' + Math.floor(Math.random() * 9999);
}

/**
 * Sequential, human friendly bill numbers, e.g. SALE-2026-0001
 */
function generateBillNumber(type) {
  var key = type + '_COUNTER';
  var next = parseInt(SCRIPT_PROPERTY.getProperty(key) || '0', 10) + 1;
  SCRIPT_PROPERTY.setProperty(key, next.toString());
  return type + '-' + new Date().getFullYear() + '-' + String(next).padStart(4, '0');
}

// ── Activity log ──────────────────────────────────────────
function logActivity(action, details) {
  try {
    var sheet = SS.getSheetByName(SHEETS.ACTIVITY_LOGS);
    if (!sheet) return;
    sheet.appendRow(['LOG-' + Date.now(), action, details, new Date().toLocaleString()]);
  } catch (e) {
    Logger.log('logActivity error: ' + e);
  }
}

// ── Settings helpers ──────────────────────────────────────
function getSetting_(key, fallback) {
  var sheet = SS.getSheetByName(SHEETS.SETTINGS);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === key) return data[i][1];
  }
  return fallback;
}

function setSetting_(key, value) {
  var sheet = SS.getSheetByName(SHEETS.SETTINGS);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return true;
    }
  }
  return false;
}

function getSettings() {
  try {
    var sheet = SS.getSheetByName(SHEETS.SETTINGS);
    var data = sheet.getDataRange().getValues();
    var out = {};
    for (var i = 1; i < data.length; i++) {
      out[data[i][0]] = data[i][1];
    }
    return { success: true, data: out };
  } catch (e) { return { success: false, message: e.toString() }; }
}

function updateSettings(settingsData) {
  try {
    Object.keys(settingsData).forEach(function (key) {
      setSetting_(key, settingsData[key]);
    });
    logActivity('SETTINGS_UPDATED', 'Store settings updated');
    return { success: true };
  } catch (e) { return { success: false, message: e.toString() }; }
}

// ── Sheet-to-object-array helper (generic) ───────────────
function sheetToObjects_(sheetName) {
  var sheet = SS.getSheetByName(sheetName);
  var data = sheet.getDataRange().getValues();
  var headers = data[0];
  var rows = [];
  for (var i = 1; i < data.length; i++) {
    var obj = {};
    for (var j = 0; j < headers.length; j++) obj[headers[j]] = data[i][j];
    rows.push(obj);
  }
  return rows;
}

/**
 * Finds the 1-based sheet row number for a given ID value in column A.
 * Returns -1 if not found.
 */
function findRowById_(sheet, id) {
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === id) return i + 1;
  }
  return -1;
}
