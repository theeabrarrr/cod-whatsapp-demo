/**
 * Dual-Mode Outbound WhatsApp Confirmation Sender & Lifecycle Link Cleanup.
 *
 * Supports:
 *  - Branch A (STARTER_WAME): $0 static https://wa.me/... link in Column P + "Manual wa.me" in Column K.
 *  - Branch B (PRO_CLOUD_API): Meta WhatsApp Cloud API v21.0 Interactive Quick Reply buttons
 *    (CONFIRM_ORDER / CANCEL_ORDER) with automatic order_confirmation_ur template fallback.
 *  - onEdit(e): Automatically clears Column P (WhatsApp_Link) when Confirmation_Status changes
 *    to Confirmed or Cancelled (including multi-row edits).
 */

const META_GRAPH_API_VERSION_ = 'v21.0';
const META_FALLBACK_TEMPLATE_NAME_ = 'order_confirmation_ur';

/**
 * Builds a concise bilingual COD order confirmation message.
 *
 * @param {Object} order
 * @param {string} brandName
 * @return {string}
 */
function buildConfirmationMessage(order, brandName) {
  var brand = String(brandName || 'Our Store').trim();
  var customer = String(order.customerName || 'Customer').trim();
  var orderId = String(order.orderId || '').trim();
  var sku = String(order.productSku || 'Item').trim();
  var city = String(order.city || '').trim();
  var amount = Number(order.salePrice) || 0;

  return (
    'Assalam-o-Alaikum ' + customer + '! ' +
    'Thank you for ordering from ' + brand + '.\n' +
    'Order ID: ' + orderId + '\n' +
    'Item: ' + sku + '\n' +
    'City: ' + city + '\n' +
    'COD Total: PKR ' + amount + '\n\n' +
    'Confirm karne ke liye YES / JI HAAN reply karein, ya cancel ke liye NO / CANCEL likhein.'
  );
}

/**
 * Builds a validated https://wa.me/{Phone}?text={URL_Encoded_Msg} URL.
 *
 * @param {string} phoneNormalized
 * @param {string} messageText
 * @return {string}
 */
function buildWaMeLink(phoneNormalized, messageText) {
  var cleanPhone = String(phoneNormalized || '').trim();
  if (!/^923[0-9]{9}$/.test(cleanPhone)) {
    throw new Error('Cannot build wa.me link for invalid normalized phone: ' + cleanPhone);
  }
  return 'https://wa.me/' + cleanPhone + '?text=' + encodeURIComponent(String(messageText || ''));
}

/**
 * Dispatches outbound confirmation for a single Orders row according to Config!B8.
 * Enforces status, idempotency (Column K), and FR-1 phone validation guards.
 *
 * @param {number} rowNumber 1-based row index in Orders (>= 2)
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object} Dispatch outcome object
 */
function dispatchOrderConfirmation(rowNumber, optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEETS.ORDERS);
  if (!sheet) {
    return { ok: false, skipped: false, reason: 'MISSING_ORDERS_SHEET', error: 'Orders sheet not found.' };
  }
  if (!rowNumber || rowNumber < 2 || rowNumber > sheet.getLastRow()) {
    return { ok: false, skipped: true, reason: 'INVALID_ROW' };
  }

  var rowValues = sheet.getRange(rowNumber, 1, 1, ORDERS_COL.WHATSAPP_LINK).getValues()[0];
  var order = mapOrderRowObject_(rowNumber, rowValues);

  // Guard 1: Only dispatch Pending orders.
  if (order.confirmationStatus !== CONFIRMATION_STATUS.PENDING) {
    return {
      ok: true,
      skipped: true,
      reason: 'NOT_PENDING',
      orderId: order.orderId,
      rowNumber: rowNumber
    };
  }

  // Guard 2 (Idempotency): Never re-send if WA_Msg_ID is already set.
  if (order.waMsgId !== '') {
    return {
      ok: true,
      skipped: true,
      reason: 'ALREADY_DISPATCHED',
      orderId: order.orderId,
      rowNumber: rowNumber,
      waMsgId: order.waMsgId
    };
  }

  // Guard 3 (FR-1 Phone Validation): Reject invalid phone safely without throwing.
  var phoneRes = normalizePakistaniPhone(order.phoneNormalized);
  if (!phoneRes.valid) {
    sheet.getRange(rowNumber, ORDERS_COL.CONFIRMATION_STATUS).setValue(CONFIRMATION_STATUS.NEEDS_REVIEW);
    sheet.getRange(rowNumber, ORDERS_COL.CUSTOMER_REPLY_RAW).setValue('Invalid Phone Number Format');
    sheet.getRange(rowNumber, ORDERS_COL.WHATSAPP_LINK).setValue('');
    return {
      ok: false,
      skipped: false,
      reason: 'INVALID_PHONE',
      error: 'Invalid Phone Number Format',
      orderId: order.orderId,
      rowNumber: rowNumber
    };
  }

  // Ensure cell retains clean normalized plain-text phone.
  if (order.phoneNormalized !== phoneRes.normalized) {
    sheet.getRange(rowNumber, ORDERS_COL.PHONE_NORMALIZED)
      .setNumberFormat('@')
      .setValue(phoneRes.normalized);
    order.phoneNormalized = phoneRes.normalized;
  }

  var config = getAppConfig(ss);

  // Branch A: STARTER_WAME ($0 / PKR 0 manual 1-tap link)
  if (config.whatsappMode === WHATSAPP_MODES.STARTER_WAME) {
    var msgText = buildConfirmationMessage(order, config.brandName);
    var waLink = buildWaMeLink(order.phoneNormalized, msgText);

    sheet.getRange(rowNumber, ORDERS_COL.WA_MSG_ID).setNumberFormat('@').setValue(MANUAL_WAME_MARKER);
    sheet.getRange(rowNumber, ORDERS_COL.WHATSAPP_LINK).setNumberFormat('@').setValue(waLink);

    return {
      ok: true,
      skipped: false,
      mode: WHATSAPP_MODES.STARTER_WAME,
      orderId: order.orderId,
      rowNumber: rowNumber,
      waMsgId: MANUAL_WAME_MARKER,
      whatsappLink: waLink
    };
  }

  // Branch B: PRO_CLOUD_API (Meta WhatsApp Cloud API v21.0)
  var creds = getMetaCredentials();
  if (!creds.metaToken || !creds.phoneNumberId) {
    return {
      ok: false,
      skipped: false,
      mode: WHATSAPP_MODES.PRO_CLOUD_API,
      reason: 'MISSING_CREDENTIALS',
      error: 'META_TOKEN or PHONE_NUMBER_ID is not configured in Script Properties.',
      orderId: order.orderId,
      rowNumber: rowNumber
    };
  }

  var apiResult = sendMetaInteractiveConfirmation_(creds, order, config.brandName);

  // Automatic fallback to approved utility template if Meta returns 131047 (24h window closed).
  if (!apiResult.ok && apiResult.metaErrorCode === 131047) {
    apiResult = sendMetaTemplateConfirmation_(creds, order, config.brandName, META_FALLBACK_TEMPLATE_NAME_);
  }

  if (apiResult.ok && apiResult.wamid) {
    sheet.getRange(rowNumber, ORDERS_COL.WA_MSG_ID).setNumberFormat('@').setValue(apiResult.wamid);
    sheet.getRange(rowNumber, ORDERS_COL.WHATSAPP_LINK).setValue('');
    return {
      ok: true,
      skipped: false,
      mode: WHATSAPP_MODES.PRO_CLOUD_API,
      orderId: order.orderId,
      rowNumber: rowNumber,
      waMsgId: apiResult.wamid,
      templateFallbackUsed: Boolean(apiResult.templateFallbackUsed)
    };
  }

  Logger.log(
    'PRO_CLOUD_API dispatch failed for ' + order.orderId +
    ' (HTTP ' + (apiResult.httpCode || 'N/A') + '): ' + (apiResult.error || 'Unknown error')
  );

  return {
    ok: false,
    skipped: false,
    mode: WHATSAPP_MODES.PRO_CLOUD_API,
    reason: 'META_API_ERROR',
    httpCode: apiResult.httpCode || 0,
    error: apiResult.error || 'Meta WhatsApp API request failed.',
    orderId: order.orderId,
    rowNumber: rowNumber
  };
}

/**
 * Sends an interactive Quick Reply button confirmation via Meta Graph API v21.0.
 *
 * @param {{metaToken: string, phoneNumberId: string}} creds
 * @param {Object} order
 * @param {string} brandName
 * @return {Object}
 */
function sendMetaInteractiveConfirmation_(creds, order, brandName) {
  var bodyText = buildConfirmationMessage(order, brandName);
  var payload = {
    messaging_product: 'whatsapp',
    recipient_type: 'individual',
    to: order.phoneNormalized,
    type: 'interactive',
    interactive: {
      type: 'button',
      body: { text: bodyText },
      action: {
        buttons: [
          {
            type: 'reply',
            reply: { id: 'CONFIRM_ORDER', title: 'Confirm Order' }
          },
          {
            type: 'reply',
            reply: { id: 'CANCEL_ORDER', title: 'Cancel Order' }
          }
        ]
      }
    }
  };

  return postMetaMessagesEndpoint_(creds, payload, false);
}

/**
 * Sends an approved Meta WhatsApp Utility Template confirmation fallback.
 *
 * @param {{metaToken: string, phoneNumberId: string}} creds
 * @param {Object} order
 * @param {string} brandName
 * @param {string=} optTemplateName
 * @return {Object}
 */
function sendMetaTemplateConfirmation_(creds, order, brandName, optTemplateName) {
  var templateName = optTemplateName || META_FALLBACK_TEMPLATE_NAME_;
  var payload = {
    messaging_product: 'whatsapp',
    to: order.phoneNormalized,
    type: 'template',
    template: {
      name: templateName,
      language: { code: 'en' },
      components: [
        {
          type: 'body',
          parameters: [
            { type: 'text', text: String(order.customerName || 'Customer') },
            { type: 'text', text: String(brandName || 'Store') },
            { type: 'text', text: String(order.orderId || '') },
            { type: 'text', text: 'PKR ' + (Number(order.salePrice) || 0) }
          ]
        }
      ]
    }
  };

  return postMetaMessagesEndpoint_(creds, payload, true);
}

/**
 * Executes HTTP POST to Meta Graph API v21.0 /{PHONE_NUMBER_ID}/messages.
 * Never logs or leaks META_TOKEN.
 *
 * @param {{metaToken: string, phoneNumberId: string}} creds
 * @param {Object} payload
 * @param {boolean} isTemplateFallback
 * @return {Object}
 */
function postMetaMessagesEndpoint_(creds, payload, isTemplateFallback) {
  var url = 'https://graph.facebook.com/' + META_GRAPH_API_VERSION_ + '/' + creds.phoneNumberId + '/messages';
  var options = {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + creds.metaToken
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    var response = UrlFetchApp.fetch(url, options);
    var httpCode = response.getResponseCode();
    var rawText = response.getContentText() || '';
    var parsed = {};
    try {
      parsed = rawText ? JSON.parse(rawText) : {};
    } catch (parseErr) {
      parsed = {};
    }

    if (httpCode >= 200 && httpCode < 300 && parsed.messages && parsed.messages[0] && parsed.messages[0].id) {
      return {
        ok: true,
        httpCode: httpCode,
        wamid: String(parsed.messages[0].id),
        templateFallbackUsed: isTemplateFallback
      };
    }

    var errObj = parsed.error || {};
    return {
      ok: false,
      httpCode: httpCode,
      metaErrorCode: errObj.code || null,
      error: errObj.message || ('HTTP ' + httpCode)
    };
  } catch (err) {
    return {
      ok: false,
      httpCode: 0,
      metaErrorCode: null,
      error: err && err.message ? err.message : String(err)
    };
  }
}

/**
 * Batch-processes all Orders rows where Confirmation_Status == 'Pending' and
 * WA_Msg_ID is empty. Protected by LockService.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object} Batch summary
 */
function sendPendingConfirmations(optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  return withScriptLock_(function () {
    var config = getAppConfig(ss);
    var sheet = ss.getSheetByName(SHEETS.ORDERS);
    var summary = {
      mode: config.whatsappMode,
      processed: 0,
      sent: 0,
      skipped: 0,
      failed: 0,
      invalidPhone: 0,
      errors: []
    };

    if (!sheet || sheet.getLastRow() < 2) {
      return summary;
    }

    var lastRow = sheet.getLastRow();
    var rows = sheet.getRange(2, 1, lastRow - 1, ORDERS_COL.WHATSAPP_LINK).getValues();

    for (var i = 0; i < rows.length; i++) {
      var rowNumber = i + 2;
      var status = String(rows[i][ORDERS_COL.CONFIRMATION_STATUS - 1] || '').trim();
      var waMsgId = String(rows[i][ORDERS_COL.WA_MSG_ID - 1] || '').trim();

      if (status !== CONFIRMATION_STATUS.PENDING || waMsgId !== '') {
        summary.skipped++;
        continue;
      }

      summary.processed++;
      var res = dispatchOrderConfirmation(rowNumber, ss);
      if (res.ok && !res.skipped) {
        summary.sent++;
      } else if (res.skipped) {
        summary.skipped++;
      } else {
        summary.failed++;
        if (res.reason === 'INVALID_PHONE') {
          summary.invalidPhone++;
        }
        summary.errors.push({
          rowNumber: rowNumber,
          orderId: res.orderId || '',
          error: res.error || res.reason || 'Dispatch failed'
        });
      }
    }

    return summary;
  });
}

/**
 * Simple onEdit trigger: clears Orders!P (WhatsApp_Link) when Confirmation_Status
 * (Column L) transitions to 'Confirmed' or 'Cancelled'.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function onEdit(e) {
  handleConfirmationStatusEdit_(e);
}

/**
 * Handles single-cell and multi-row edits intersecting Orders!L2:L.
 *
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e
 */
function handleConfirmationStatusEdit_(e) {
  if (!e || !e.range) {
    return;
  }

  var range = e.range;
  var sheet = range.getSheet();
  if (!sheet || sheet.getName() !== SHEETS.ORDERS) {
    return;
  }

  var startCol = range.getColumn();
  var endCol = startCol + range.getNumColumns() - 1;
  if (ORDERS_COL.CONFIRMATION_STATUS < startCol || ORDERS_COL.CONFIRMATION_STATUS > endCol) {
    return;
  }

  var startRow = range.getRow();
  var numRows = range.getNumRows();
  var firstDataRow = Math.max(startRow, 2);
  var lastRow = startRow + numRows - 1;
  if (lastRow < 2) {
    return;
  }

  var count = lastRow - firstDataRow + 1;
  var statusValues = sheet.getRange(firstDataRow, ORDERS_COL.CONFIRMATION_STATUS, count, 1).getValues();

  for (var i = 0; i < statusValues.length; i++) {
    var status = String(statusValues[i][0] || '').trim();
    if (status === CONFIRMATION_STATUS.CONFIRMED || status === CONFIRMATION_STATUS.CANCELLED) {
      sheet.getRange(firstDataRow + i, ORDERS_COL.WHATSAPP_LINK).setValue('');
    }
  }
}
