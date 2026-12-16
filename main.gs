/**
 * Custom Spreadsheet Menu ("COD Automation") & Live Demo Orchestration.
 *
 * Exposes:
 *  - onOpen(e): Builds the "COD Automation" menu on workbook open.
 *  - simulateNewOrderDemo(): Appends a realistic Pakistani COD demo order and routes via Config!B8.
 *  - switchWhatsAppMode(): One-click toggle between STARTER_WAME and PRO_CLOUD_API.
 *  - runSendPendingConfirmations(): Batch-processes Pending orders with empty WA_Msg_ID.
 *  - setupVerifyScriptProperties(): Native UI prompt wizard to store/verify secrets safely.
 */

const DEMO_CATALOG_SAMPLES_ = [
  { customerName: 'Ayesha Siddiqui', city: 'Lahore', productSku: 'Zayra 3-Pc Lawn Pret (M)', salePrice: 3850, productCost: 1950 },
  { customerName: 'Hamza Tariq', city: 'Karachi', productSku: 'Essential Linen Kurta (L)', salePrice: 3200, productCost: 1550 },
  { customerName: 'Fatima Noor', city: 'Islamabad', productSku: 'Embroidered Festive Unstitched', salePrice: 5400, productCost: 2700 },
  { customerName: 'Usman Raza', city: 'Rawalpindi', productSku: 'Winter Fleece Hoodie (XL)', salePrice: 4100, productCost: 2050 }
];

/**
 * Simple onOpen trigger building the "COD Automation" custom menu.
 *
 * @param {GoogleAppsScript.Events.SheetsOnOpen=} optEvent
 */
function onOpen(optEvent) {
  var ui = SpreadsheetApp.getUi();
  ui.createMenu('COD Automation')
    .addItem('Simulate New Order (Demo)', 'simulateNewOrderDemo')
    .addItem('Switch WhatsApp Mode (Starter / Pro)', 'switchWhatsAppMode')
    .addItem('Send Pending Confirmations', 'runSendPendingConfirmations')
    .addSeparator()
    .addItem('Setup / Verify Script Properties', 'setupVerifyScriptProperties')
    .addItem('Initialize / Repair Sheet Structure', 'setupSheetStructure')
    .addToUi();
}

/**
 * Appends a realistic dummy Pakistani COD order using Config!B6 (Demo Test Recipient Phone),
 * routes through the active mode in Config!B8, and surfaces an operator toast.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object} Simulation outcome
 */
function simulateNewOrderDemo(optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(SHEETS.ORDERS) || !ss.getSheetByName(SHEETS.CONFIG)) {
    setupSheetStructure(ss);
  }

  var config = getAppConfig(ss);
  var ordersSheet = ss.getSheetByName(SHEETS.ORDERS);
  var existingOrderCount = Math.max(ordersSheet.getLastRow() - 1, 0);
  var sample = DEMO_CATALOG_SAMPLES_[existingOrderCount % DEMO_CATALOG_SAMPLES_.length];

  return withScriptLock_(function () {
    var nextOrderId = generateNextOrderId(ss);
    var appendRes = appendOrderRow({
      orderId: nextOrderId,
      customerName: sample.customerName,
      phone: config.demoPhone,
      city: sample.city,
      productSku: sample.productSku,
      salePrice: sample.salePrice,
      productCost: sample.productCost
    }, ss);

    if (!appendRes.phoneValid) {
      ss.toast(
        'Order ' + appendRes.orderId + ' marked "Needs Review" (Invalid Phone Number Format). ' +
        'Enter a valid Pakistani mobile number (e.g. 923001234567) in Config!B6.',
        'Demo Phone Needed (' + config.whatsappMode + ')',
        6
      );
      return {
        ok: false,
        reason: 'INVALID_DEMO_PHONE',
        orderId: appendRes.orderId,
        rowNumber: appendRes.rowNumber,
        mode: config.whatsappMode
      };
    }

    var dispatchRes = dispatchOrderConfirmation(appendRes.rowNumber, ss);
    if (dispatchRes.ok && config.whatsappMode === WHATSAPP_MODES.STARTER_WAME) {
      ss.toast(
        'STARTER_WAME ($0 cost): Order ' + appendRes.orderId + ' added with 1-tap wa.me link in Orders!P' + appendRes.rowNumber + '.',
        'Demo Order Simulated',
        5
      );
    } else if (dispatchRes.ok && config.whatsappMode === WHATSAPP_MODES.PRO_CLOUD_API) {
      ss.toast(
        'PRO_CLOUD_API: Interactive WhatsApp buttons sent for ' + appendRes.orderId + ' (' + dispatchRes.waMsgId + ').',
        'Demo Order Simulated',
        5
      );
    } else {
      ss.toast(
        'Order ' + appendRes.orderId + ' created, but dispatch failed (' + config.whatsappMode + '): ' +
        (dispatchRes.error || dispatchRes.reason || 'Check Script Properties'),
        'Dispatch Warning',
        6
      );
    }

    return {
      ok: dispatchRes.ok,
      orderId: appendRes.orderId,
      rowNumber: appendRes.rowNumber,
      mode: config.whatsappMode,
      dispatch: dispatchRes
    };
  });
}

/**
 * Toggles Config!B8 (WhatsApp_Mode) between STARTER_WAME and PRO_CLOUD_API
 * and shows a confirmation toast for live client demonstrations.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {string} The newly active WhatsApp mode
 */
function switchWhatsAppMode(optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var configSheet = ss.getSheetByName(SHEETS.CONFIG);
  if (!configSheet) {
    setupSheetStructure(ss);
    configSheet = ss.getSheetByName(SHEETS.CONFIG);
  }

  var currentMode = getAppConfig(ss).whatsappMode;
  var nextMode = (currentMode === WHATSAPP_MODES.STARTER_WAME)
    ? WHATSAPP_MODES.PRO_CLOUD_API
    : WHATSAPP_MODES.STARTER_WAME;

  configSheet.getRange(CONFIG_CELLS.WHATSAPP_MODE).setValue(nextMode);
  SpreadsheetApp.flush();

  var label = (nextMode === WHATSAPP_MODES.STARTER_WAME)
    ? 'STARTER_WAME ($0 / PKR 0 manual 1-tap wa.me links)'
    : 'PRO_CLOUD_API (Meta Cloud API + Gemini automation)';

  ss.toast('Active WhatsApp mode switched to: ' + label, 'Mode Switched', 5);
  return nextMode;
}

/**
 * Menu wrapper for batch-processing Pending confirmations and showing a toast summary.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object}
 */
function runSendPendingConfirmations(optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var summary = sendPendingConfirmations(ss);

  ss.toast(
    'Mode: ' + summary.mode + ' | Sent: ' + summary.sent +
    ' | Skipped: ' + summary.skipped + ' | Failed: ' + summary.failed,
    'Pending Confirmations Complete',
    5
  );

  return summary;
}

/**
 * Native prompt wizard to store and verify private API credentials in Script Properties.
 * Never displays raw secret values in prompts or alerts.
 *
 * @return {Object.<string, boolean>} Updated Script Properties status map
 */
function setupVerifyScriptProperties() {
  var ui = SpreadsheetApp.getUi();
  var initialStatus = getScriptPropertiesStatus();

  var statusSummary =
    'Current Script Properties Status (secrets are never displayed):\n\n' +
    '• META_TOKEN: ' + (initialStatus.META_TOKEN ? 'SET' : 'NOT SET') + '\n' +
    '• PHONE_NUMBER_ID: ' + (initialStatus.PHONE_NUMBER_ID ? 'SET' : 'NOT SET') + '\n' +
    '• VERIFY_TOKEN: ' + (initialStatus.VERIFY_TOKEN ? 'SET' : 'NOT SET') + '\n' +
    '• GEMINI_API_KEY: ' + (initialStatus.GEMINI_API_KEY ? 'SET' : 'NOT SET') + '\n\n' +
    'Click OK to enter or update keys (leave blank to keep existing, Cancel to exit).';

  var proceed = ui.alert('Setup / Verify Script Properties', statusSummary, ui.ButtonSet.OK_CANCEL);
  if (proceed !== ui.Button.OK) {
    return initialStatus;
  }

  var prompts = [
    { key: SCRIPT_PROP_KEYS.META_TOKEN, label: 'Meta WhatsApp Cloud API Permanent/System Token (META_TOKEN)' },
    { key: SCRIPT_PROP_KEYS.PHONE_NUMBER_ID, label: 'Meta WhatsApp Phone Number ID (PHONE_NUMBER_ID)' },
    { key: SCRIPT_PROP_KEYS.VERIFY_TOKEN, label: 'Webhook Verification Token (VERIFY_TOKEN)' },
    { key: SCRIPT_PROP_KEYS.GEMINI_API_KEY, label: 'Google AI Studio Gemini API Key (GEMINI_API_KEY)' }
  ];

  for (var i = 0; i < prompts.length; i++) {
    var item = prompts[i];
    var currentSet = initialStatus[item.key] ? 'Currently SET' : 'Currently NOT SET';
    var res = ui.prompt(
      'Configure ' + item.key,
      item.label + '\n[' + currentSet + '] Leave blank to keep existing value, or Cancel to stop.',
      ui.ButtonSet.OK_CANCEL
    );

    if (res.getSelectedButton() !== ui.Button.OK) {
      break;
    }

    var inputVal = String(res.getResponseText() || '').trim();
    if (inputVal) {
      setScriptSecret(item.key, inputVal);
    }
  }

  var updatedStatus = getScriptPropertiesStatus();
  var finalBody =
    'Updated Script Properties Status:\n\n' +
    '• META_TOKEN: ' + (updatedStatus.META_TOKEN ? 'SET' : 'NOT SET') + '\n' +
    '• PHONE_NUMBER_ID: ' + (updatedStatus.PHONE_NUMBER_ID ? 'SET' : 'NOT SET') + '\n' +
    '• VERIFY_TOKEN: ' + (updatedStatus.VERIFY_TOKEN ? 'SET' : 'NOT SET') + '\n' +
    '• GEMINI_API_KEY: ' + (updatedStatus.GEMINI_API_KEY ? 'SET' : 'NOT SET');

  ui.alert('Script Properties Verified', finalBody, ui.ButtonSet.OK);
  return updatedStatus;
}
