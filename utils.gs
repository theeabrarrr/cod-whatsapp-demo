/**
 * Shared constants, phone normalizer, Config reader, bottom-up order lookup,
 * CacheService deduplication, LockService wrapper, and Script Properties helpers.
 *
 * All shared top-level constants across the Apps Script V8 global namespace live here.
 */

const SHEETS = Object.freeze({
  ORDERS: 'Orders',
  DASHBOARD: 'Dashboard',
  CONFIG: 'Config'
});

const CONFIG_CELLS = Object.freeze({
  BRAND_NAME: 'B2',
  FORWARD_COURIER: 'B3',
  RTO_PENALTY: 'B4',
  META_MSG_COST: 'B5',
  DEMO_PHONE: 'B6',
  GEMINI_ENABLED: 'B7',
  WHATSAPP_MODE: 'B8'
});

const WHATSAPP_MODES = Object.freeze({
  STARTER_WAME: 'STARTER_WAME',
  PRO_CLOUD_API: 'PRO_CLOUD_API'
});

const CONFIRMATION_STATUS = Object.freeze({
  PENDING: 'Pending',
  CONFIRMED: 'Confirmed',
  CANCELLED: 'Cancelled',
  NEEDS_REVIEW: 'Needs Review'
});

const DELIVERY_STATUS = Object.freeze({
  AWAITING_DISPATCH: 'Awaiting Dispatch',
  IN_TRANSIT: 'In Transit',
  DELIVERED: 'Delivered',
  RETURNED_RTO: 'Returned (RTO)'
});

const ORDERS_COL = Object.freeze({
  ORDER_ID: 1,            // A
  TIMESTAMP: 2,           // B
  CUSTOMER_NAME: 3,       // C
  PHONE_NORMALIZED: 4,    // D
  CITY: 5,                // E
  PRODUCT_SKU: 6,         // F
  SALE_PRICE_PKR: 7,      // G
  PRODUCT_COST_PKR: 8,    // H
  FORWARD_COURIER_PKR: 9, // I
  RTO_PENALTY_PKR: 10,    // J
  WA_MSG_ID: 11,          // K
  CONFIRMATION_STATUS: 12,// L
  CUSTOMER_REPLY_RAW: 13, // M
  DELIVERY_STATUS: 14,    // N
  NET_PROFIT_PKR: 15,     // O
  WHATSAPP_LINK: 16       // P
});

const SCRIPT_PROP_KEYS = Object.freeze({
  META_TOKEN: 'META_TOKEN',
  PHONE_NUMBER_ID: 'PHONE_NUMBER_ID',
  VERIFY_TOKEN: 'VERIFY_TOKEN',
  GEMINI_API_KEY: 'GEMINI_API_KEY'
});

const MANUAL_WAME_MARKER = 'Manual wa.me';
const CACHE_TTL_SECONDS = 600;

/**
 * Normalizes Pakistani mobile numbers into 12-digit E.164 format without '+'
 * (pattern: ^923[0-9]{9}$).
 *
 * Handles:
 *  - +92 300-1234567
 *  - 0092 (300) 123-4567
 *  - 03001234567 (11 digits)
 *  - 3001234567 (10 digits)
 *  - 923001234567 (12 digits, string or numeric)
 *
 * @param {string|number|null|undefined} rawPhone
 * @return {{valid: boolean, normalized: string, raw: string}}
 */
function normalizePakistaniPhone(rawPhone) {
  var raw = (rawPhone === null || rawPhone === undefined) ? '' : String(rawPhone).trim();
  if (!raw) {
    return { valid: false, normalized: '', raw: raw };
  }

  // Strip whitespace, hyphens, parentheses, brackets, and dots.
  var cleaned = raw.replace(/[\s\-\(\)\[\]\.]/g, '');

  // Strip leading '+' (can appear once at start).
  if (cleaned.charAt(0) === '+') {
    cleaned = cleaned.substring(1);
  }

  // Strip leading international '00' prefix without touching single leading '0' of '03xx'.
  if (cleaned.indexOf('00') === 0) {
    cleaned = cleaned.substring(2);
  }

  // Reject immediately if any non-digit character remains (e.g., '923xxxxxxxxx', letters).
  if (!/^\d+$/.test(cleaned)) {
    return { valid: false, normalized: '', raw: raw };
  }

  // Convert local formats to 923xxxxxxxxx.
  if (cleaned.indexOf('03') === 0 && cleaned.length === 11) {
    cleaned = '92' + cleaned.substring(1);
  } else if (cleaned.charAt(0) === '3' && cleaned.length === 10) {
    cleaned = '92' + cleaned;
  }

  if (!/^923[0-9]{9}$/.test(cleaned)) {
    return { valid: false, normalized: '', raw: raw };
  }

  return { valid: true, normalized: cleaned, raw: raw };
}

/**
 * Batch-reads Config!B2:B8 and returns typed application configuration.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object}
 */
function getAppConfig(optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = ss ? ss.getSheetByName(SHEETS.CONFIG) : null;

  var defaults = {
    brandName: 'Zayra Apparel PK',
    forwardCourier: 220,
    rtoPenalty: 380,
    metaMsgCost: 4.15,
    demoPhone: '923xxxxxxxxx',
    geminiEnabled: true,
    whatsappMode: WHATSAPP_MODES.STARTER_WAME
  };

  if (!configSheet) {
    return defaults;
  }

  var values = configSheet.getRange('B2:B8').getValues();
  var brandRaw = String(values[0][0] || '').trim();
  var courierNum = Number(values[1][0]);
  var rtoNum = Number(values[2][0]);
  var metaCostNum = Number(values[3][0]);
  var demoPhoneRaw = (values[4][0] === null || values[4][0] === undefined) ? '' : String(values[4][0]).trim();
  var geminiRaw = values[5][0];
  var modeRaw = String(values[6][0] || '').trim();

  var geminiEnabled = defaults.geminiEnabled;
  if (typeof geminiRaw === 'boolean') {
    geminiEnabled = geminiRaw;
  } else if (String(geminiRaw).trim() !== '') {
    geminiEnabled = String(geminiRaw).trim().toUpperCase() === 'TRUE';
  }

  var whatsappMode = (modeRaw === WHATSAPP_MODES.PRO_CLOUD_API)
    ? WHATSAPP_MODES.PRO_CLOUD_API
    : WHATSAPP_MODES.STARTER_WAME;

  return {
    brandName: brandRaw || defaults.brandName,
    forwardCourier: (!isNaN(courierNum) && values[1][0] !== '' && courierNum >= 0) ? courierNum : defaults.forwardCourier,
    rtoPenalty: (!isNaN(rtoNum) && values[2][0] !== '' && rtoNum >= 0) ? rtoNum : defaults.rtoPenalty,
    metaMsgCost: (!isNaN(metaCostNum) && values[3][0] !== '' && metaCostNum >= 0) ? metaCostNum : defaults.metaMsgCost,
    demoPhone: demoPhoneRaw || defaults.demoPhone,
    geminiEnabled: geminiEnabled,
    whatsappMode: whatsappMode
  };
}

/**
 * Reads a secret value from Script Properties.
 *
 * @param {string} key
 * @return {string}
 */
function getScriptSecret(key) {
  var val = PropertiesService.getScriptProperties().getProperty(key);
  return val ? String(val).trim() : '';
}

/**
 * Writes a secret value to Script Properties.
 *
 * @param {string} key
 * @param {string} value
 */
function setScriptSecret(key, value) {
  var trimmed = (value === null || value === undefined) ? '' : String(value).trim();
  if (!trimmed) {
    return;
  }
  PropertiesService.getScriptProperties().setProperty(key, trimmed);
}

/**
 * Returns Meta WhatsApp Cloud API credentials from Script Properties.
 *
 * @return {{metaToken: string, phoneNumberId: string, verifyToken: string}}
 */
function getMetaCredentials() {
  return {
    metaToken: getScriptSecret(SCRIPT_PROP_KEYS.META_TOKEN),
    phoneNumberId: getScriptSecret(SCRIPT_PROP_KEYS.PHONE_NUMBER_ID),
    verifyToken: getScriptSecret(SCRIPT_PROP_KEYS.VERIFY_TOKEN)
  };
}

/**
 * Returns Gemini API key from Script Properties.
 *
 * @return {string}
 */
function getGeminiApiKey() {
  return getScriptSecret(SCRIPT_PROP_KEYS.GEMINI_API_KEY);
}

/**
 * Returns boolean presence map for all required Script Properties.
 * Never exposes secret values.
 *
 * @return {Object.<string, boolean>}
 */
function getScriptPropertiesStatus() {
  return {
    META_TOKEN: Boolean(getScriptSecret(SCRIPT_PROP_KEYS.META_TOKEN)),
    PHONE_NUMBER_ID: Boolean(getScriptSecret(SCRIPT_PROP_KEYS.PHONE_NUMBER_ID)),
    VERIFY_TOKEN: Boolean(getScriptSecret(SCRIPT_PROP_KEYS.VERIFY_TOKEN)),
    GEMINI_API_KEY: Boolean(getScriptSecret(SCRIPT_PROP_KEYS.GEMINI_API_KEY))
  };
}

/**
 * Formats a Date into 'YYYY-MM-DD HH:mm PKT' in Asia/Karachi timezone.
 *
 * @param {Date=} optDate
 * @return {string}
 */
function formatPktTimestamp(optDate) {
  var date = optDate || new Date();
  return Utilities.formatDate(date, 'Asia/Karachi', "yyyy-MM-dd HH:mm 'PKT'");
}

/**
 * Finds the 1-based row number for an Order_ID in Orders!A2:A, or -1 if absent.
 *
 * @param {string} orderId
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {number}
 */
function findOrderRowById(orderId, optSpreadsheet) {
  var target = String(orderId || '').trim();
  if (!target) {
    return -1;
  }
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEETS.ORDERS);
  if (!sheet) {
    return -1;
  }
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return -1;
  }

  var ids = sheet.getRange(2, ORDERS_COL.ORDER_ID, lastRow - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === target) {
      return i + 2;
    }
  }
  return -1;
}

/**
 * Generates the next sequential Order_ID (e.g. ORD-1001, ORD-1002).
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {string}
 */
function generateNextOrderId(optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEETS.ORDERS);
  var maxNum = 1000;

  if (sheet && sheet.getLastRow() >= 2) {
    var ids = sheet.getRange(2, ORDERS_COL.ORDER_ID, sheet.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      var match = /^ORD-(\d+)$/i.exec(String(ids[i][0] || '').trim());
      if (match) {
        var num = parseInt(match[1], 10);
        if (num > maxNum) {
          maxNum = num;
        }
      }
    }
  }

  return 'ORD-' + (maxNum + 1);
}

/**
 * Scans Orders bottom-up to find the latest 'Pending' order matching phone.
 *
 * @param {string|number} phone
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object|null}
 */
function findLatestPendingOrderByPhone(phone, optSpreadsheet) {
  var phoneResult = normalizePakistaniPhone(phone);
  if (!phoneResult.valid) {
    return null;
  }

  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEETS.ORDERS);
  if (!sheet) {
    return null;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return null;
  }

  var rows = sheet.getRange(2, 1, lastRow - 1, ORDERS_COL.WHATSAPP_LINK).getValues();
  for (var i = rows.length - 1; i >= 0; i--) {
    var row = rows[i];
    var status = String(row[ORDERS_COL.CONFIRMATION_STATUS - 1] || '').trim();
    if (status !== CONFIRMATION_STATUS.PENDING) {
      continue;
    }

    var rowPhone = normalizePakistaniPhone(row[ORDERS_COL.PHONE_NORMALIZED - 1]);
    if (rowPhone.valid && rowPhone.normalized === phoneResult.normalized) {
      return mapOrderRowObject_(i + 2, row);
    }
  }

  return null;
}

/**
 * Maps a raw 16-column Orders row array into a structured object.
 *
 * @param {number} rowNumber
 * @param {Array} row
 * @return {Object}
 */
function mapOrderRowObject_(rowNumber, row) {
  return {
    rowNumber: rowNumber,
    orderId: String(row[ORDERS_COL.ORDER_ID - 1] || '').trim(),
    timestamp: String(row[ORDERS_COL.TIMESTAMP - 1] || '').trim(),
    customerName: String(row[ORDERS_COL.CUSTOMER_NAME - 1] || '').trim(),
    phoneNormalized: String(row[ORDERS_COL.PHONE_NORMALIZED - 1] || '').trim(),
    city: String(row[ORDERS_COL.CITY - 1] || '').trim(),
    productSku: String(row[ORDERS_COL.PRODUCT_SKU - 1] || '').trim(),
    salePrice: Number(row[ORDERS_COL.SALE_PRICE_PKR - 1]) || 0,
    productCost: Number(row[ORDERS_COL.PRODUCT_COST_PKR - 1]) || 0,
    forwardCourier: Number(row[ORDERS_COL.FORWARD_COURIER_PKR - 1]) || 0,
    rtoPenalty: Number(row[ORDERS_COL.RTO_PENALTY_PKR - 1]) || 0,
    waMsgId: String(row[ORDERS_COL.WA_MSG_ID - 1] || '').trim(),
    confirmationStatus: String(row[ORDERS_COL.CONFIRMATION_STATUS - 1] || '').trim(),
    customerReplyRaw: String(row[ORDERS_COL.CUSTOMER_REPLY_RAW - 1] || '').trim(),
    deliveryStatus: String(row[ORDERS_COL.DELIVERY_STATUS - 1] || '').trim(),
    whatsappLink: String(row[ORDERS_COL.WHATSAPP_LINK - 1] || '').trim()
  };
}

/**
 * Appends a new order row to Orders with Order_ID idempotency, FR-1 phone
 * normalization/rejection, and Column O Net_Profit_PKR formula.
 *
 * @param {Object} orderData
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object}
 */
function appendOrderRow(orderData, optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEETS.ORDERS);
  if (!sheet) {
    throw new Error('Orders sheet not found. Run setupSheetStructure() first.');
  }

  var data = orderData || {};
  var orderId = String(data.orderId || '').trim() || generateNextOrderId(ss);

  var existingRow = findOrderRowById(orderId, ss);
  if (existingRow !== -1) {
    return {
      created: false,
      duplicate: true,
      rowNumber: existingRow,
      orderId: orderId
    };
  }

  var config = getAppConfig(ss);
  var phoneRes = normalizePakistaniPhone(data.phone);
  var timestamp = data.timestamp ? String(data.timestamp) : formatPktTimestamp(new Date());
  var customerName = String(data.customerName || 'Valued Customer').trim();
  var city = String(data.city || 'Lahore').trim();
  var productSku = String(data.productSku || 'COD-ITEM-01').trim();
  var salePrice = Number(data.salePrice) || 0;
  var productCost = Number(data.productCost) || 0;
  var forwardCourier = (data.forwardCourier !== undefined && data.forwardCourier !== null && data.forwardCourier !== '')
    ? Number(data.forwardCourier)
    : config.forwardCourier;
  var rtoPenalty = (data.rtoPenalty !== undefined && data.rtoPenalty !== null && data.rtoPenalty !== '')
    ? Number(data.rtoPenalty)
    : config.rtoPenalty;

  // FR-1 Edge Case: invalid phone marks Needs Review + Invalid Phone Number Format.
  var confirmationStatus = phoneRes.valid
    ? CONFIRMATION_STATUS.PENDING
    : CONFIRMATION_STATUS.NEEDS_REVIEW;
  var customerReplyRaw = phoneRes.valid ? '' : 'Invalid Phone Number Format';
  var phoneCellVal = phoneRes.valid ? phoneRes.normalized : phoneRes.raw;
  var deliveryStatus = String(data.deliveryStatus || DELIVERY_STATUS.AWAITING_DISPATCH);

  var nextRow = Math.max(sheet.getLastRow() + 1, 2);

  // Enforce plain-text '@' format on phone, timestamp, WA_Msg_ID, and WhatsApp_Link.
  sheet.getRange(nextRow, ORDERS_COL.TIMESTAMP).setNumberFormat('@');
  sheet.getRange(nextRow, ORDERS_COL.PHONE_NORMALIZED).setNumberFormat('@');
  sheet.getRange(nextRow, ORDERS_COL.WA_MSG_ID).setNumberFormat('@');
  sheet.getRange(nextRow, ORDERS_COL.WHATSAPP_LINK).setNumberFormat('@');

  sheet.getRange(nextRow, 1, 1, 14).setValues([[
    orderId,
    timestamp,
    customerName,
    phoneCellVal,
    city,
    productSku,
    salePrice,
    productCost,
    forwardCourier,
    rtoPenalty,
    '',
    confirmationStatus,
    customerReplyRaw,
    deliveryStatus
  ]]);

  sheet.getRange(nextRow, ORDERS_COL.NET_PROFIT_PKR).setFormula(
    '=IF(L' + nextRow + '="Cancelled", 0, IF(N' + nextRow + '="Returned (RTO)", -J' + nextRow + ', G' + nextRow + '-H' + nextRow + '-I' + nextRow + '))'
  );
  sheet.getRange(nextRow, ORDERS_COL.WHATSAPP_LINK).setValue('');

  return {
    created: true,
    duplicate: false,
    rowNumber: nextRow,
    orderId: orderId,
    phoneValid: phoneRes.valid,
    phoneNormalized: phoneRes.normalized
  };
}

/**
 * Checks whether an inbound WhatsApp message ID was already processed within TTL.
 *
 * @param {string} messageId
 * @return {boolean}
 */
function isDuplicateInboundMessage(messageId) {
  var id = String(messageId || '').trim();
  if (!id) {
    return false;
  }
  var cache = CacheService.getScriptCache();
  return cache.get('wa_msg_' + id) !== null;
}

/**
 * Marks an inbound WhatsApp message ID as processed in CacheService (600s TTL).
 *
 * @param {string} messageId
 */
function markInboundMessageProcessed(messageId) {
  var id = String(messageId || '').trim();
  if (!id) {
    return;
  }
  var cache = CacheService.getScriptCache();
  cache.put('wa_msg_' + id, '1', CACHE_TTL_SECONDS);
}

/**
 * Claims an inbound WhatsApp message ID atomically in CacheService.
 * Returns true if newly claimed, false if already seen.
 *
 * @param {string} messageId
 * @return {boolean}
 */
function claimInboundMessageId(messageId) {
  var id = String(messageId || '').trim();
  if (!id) {
    return true;
  }
  if (isDuplicateInboundMessage(id)) {
    return false;
  }
  markInboundMessageProcessed(id);
  return true;
}

/**
 * Executes a callback under LockService.getScriptLock() and always releases the lock.
 *
 * @param {Function} fn
 * @param {number=} optTimeoutMs
 * @return {*}
 */
function withScriptLock_(fn, optTimeoutMs) {
  var lock = LockService.getScriptLock();
  var acquired = lock.tryLock(optTimeoutMs || 10000);
  if (!acquired) {
    throw new Error('Could not acquire script lock within timeout.');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}
