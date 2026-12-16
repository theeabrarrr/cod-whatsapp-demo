/**
 * Inbound Webhook Endpoints (doGet / doPost) & 3-Tier Roman Urdu Intent Classifier.
 *
 * Handles:
 *  - Meta WhatsApp Cloud API verification challenge (doGet)
 *  - Meta WhatsApp inbound message & button reply webhooks (doPost)
 *  - External JSON order ingestion webhooks (Shopify / WooCommerce / custom forms)
 *  - 3-tier classification: Tier A (Deterministic) -> Tier B (Gemini Flash-Lite JSON) -> Tier C (Failsafe)
 */

const GEMINI_ENDPOINT_BASE_ =
  'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-lite:generateContent';
const GEMINI_TIMEOUT_BUDGET_MS_ = 3500;

/**
 * Meta WhatsApp Webhook verification endpoint.
 * Validates hub.mode == 'subscribe' and strict match against VERIFY_TOKEN.
 *
 * @param {GoogleAppsScript.Events.DoGet} e
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var mode = String(params['hub.mode'] || '').trim();
  var token = String(params['hub.verify_token'] || '').trim();
  var challenge = String(params['hub.challenge'] || '');
  var storedToken = getMetaCredentials().verifyToken;

  if (mode === 'subscribe' && storedToken !== '' && token === storedToken) {
    return ContentService.createTextOutput(challenge).setMimeType(ContentService.MimeType.TEXT);
  }

  return ContentService.createTextOutput('Forbidden').setMimeType(ContentService.MimeType.TEXT);
}

/**
 * Inbound HTTP POST handler for Meta WhatsApp webhooks & external order JSON webhooks.
 * Always returns HTTP 200 JSON so webhook providers never enter retry storms.
 *
 * @param {GoogleAppsScript.Events.DoPost} e
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  try {
    var rawBody = (e && e.postData && e.postData.contents) ? String(e.postData.contents) : '';
    if (!rawBody) {
      return jsonOkResponse_({ status: 'ok', ignored: true, reason: 'EMPTY_BODY' });
    }

    var payload = JSON.parse(rawBody);
    if (!payload || typeof payload !== 'object') {
      return jsonOkResponse_({ status: 'ok', ignored: true, reason: 'INVALID_PAYLOAD' });
    }

    // Route 1: Meta WhatsApp Cloud API webhook events.
    if (payload.object === 'whatsapp_business_account' || Array.isArray(payload.entry)) {
      var metaSummary = processMetaWebhookPayload_(payload);
      return jsonOkResponse_({ status: 'ok', source: 'meta_webhook', summary: metaSummary });
    }

    // Route 2: External e-commerce order JSON webhook (Shopify, WooCommerce, custom forms).
    if (isExternalOrderPayload_(payload)) {
      var orderSummary = processExternalOrderWebhook_(payload);
      return jsonOkResponse_({ status: 'ok', source: 'external_order', summary: orderSummary });
    }

    return jsonOkResponse_({ status: 'ok', ignored: true, reason: 'UNRECOGNIZED_PAYLOAD' });
  } catch (err) {
    Logger.log('doPost error (handled gracefully): ' + (err && err.message ? err.message : String(err)));
    return jsonOkResponse_({
      status: 'ok',
      handledError: true,
      message: err && err.message ? err.message : String(err)
    });
  }
}

/**
 * Builds a ContentService JSON response (HTTP 200).
 *
 * @param {Object} data
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function jsonOkResponse_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Detects whether a JSON payload looks like an external order creation webhook.
 *
 * @param {Object} payload
 * @return {boolean}
 */
function isExternalOrderPayload_(payload) {
  return Boolean(
    payload.phone !== undefined ||
    payload.customer_phone !== undefined ||
    (payload.shipping_address && payload.shipping_address.phone !== undefined) ||
    (payload.billing && payload.billing.phone !== undefined) ||
    payload.order_id !== undefined ||
    payload.orderId !== undefined
  );
}

/**
 * Normalizes an external order webhook (Shopify / WooCommerce / custom form),
 * appends the row with idempotency, and dispatches confirmation via active Config!B8 mode.
 *
 * @param {Object} payload
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object}
 */
function processExternalOrderWebhook_(payload, optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var shipping = payload.shipping_address || {};
  var billing = payload.billing || {};
  var customer = payload.customer || {};
  var firstLine = (Array.isArray(payload.line_items) && payload.line_items[0]) ? payload.line_items[0] : {};

  var rawPhone =
    payload.phone ||
    payload.customer_phone ||
    shipping.phone ||
    billing.phone ||
    customer.phone ||
    '';

  var customerName =
    payload.customer_name ||
    payload.customerName ||
    shipping.name ||
    ((billing.first_name || billing.last_name) ? ((billing.first_name || '') + ' ' + (billing.last_name || '')).trim() : '') ||
    ((customer.first_name || customer.last_name) ? ((customer.first_name || '') + ' ' + (customer.last_name || '')).trim() : '') ||
    'Valued Customer';

  var orderId = payload.order_id || payload.orderId || payload.name || '';
  var city = payload.city || shipping.city || billing.city || 'Lahore';
  var sku = payload.product_sku || payload.productSku || payload.sku || firstLine.sku || firstLine.title || firstLine.name || 'COD-ITEM-01';
  var salePrice = Number(payload.sale_price || payload.salePrice || payload.total_price || payload.total || 0) || 0;
  var productCost = Number(payload.product_cost || payload.productCost || payload.cogs || 0) || 0;

  return withScriptLock_(function () {
    var appendRes = appendOrderRow({
      orderId: orderId,
      customerName: customerName,
      phone: rawPhone,
      city: city,
      productSku: sku,
      salePrice: salePrice,
      productCost: productCost,
      forwardCourier: payload.forward_courier || payload.forwardCourier,
      rtoPenalty: payload.rto_penalty || payload.rtoPenalty
    }, ss);

    if (appendRes.duplicate) {
      return { action: 'duplicate_skipped', orderId: appendRes.orderId, rowNumber: appendRes.rowNumber };
    }

    if (!appendRes.phoneValid) {
      return {
        action: 'marked_needs_review_invalid_phone',
        orderId: appendRes.orderId,
        rowNumber: appendRes.rowNumber
      };
    }

    var dispatchRes = dispatchOrderConfirmation(appendRes.rowNumber, ss);
    return {
      action: 'created_and_dispatched',
      orderId: appendRes.orderId,
      rowNumber: appendRes.rowNumber,
      dispatch: dispatchRes
    };
  });
}

/**
 * Processes Meta WhatsApp webhook entries, ignoring status-only events,
 * deduplicating message.id via CacheService, matching latest Pending order
 * bottom-up, and updating status + Customer_Reply_Raw.
 *
 * @param {Object} payload
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet
 * @return {Object}
 */
function processMetaWebhookPayload_(payload, optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  var summary = {
    processedMessages: 0,
    ignoredStatusEvents: 0,
    duplicatesSkipped: 0,
    unmatchedSenders: 0,
    updatedRows: []
  };

  var entries = Array.isArray(payload.entry) ? payload.entry : [];
  var config = getAppConfig(ss);

  for (var eIdx = 0; eIdx < entries.length; eIdx++) {
    var changes = Array.isArray(entries[eIdx].changes) ? entries[eIdx].changes : [];
    for (var cIdx = 0; cIdx < changes.length; cIdx++) {
      var value = changes[cIdx] && changes[cIdx].value ? changes[cIdx].value : {};

      // Ignore delivery/read/sent status callbacks cleanly.
      if (!Array.isArray(value.messages) || value.messages.length === 0) {
        if (Array.isArray(value.statuses)) {
          summary.ignoredStatusEvents += value.statuses.length;
        }
        continue;
      }

      for (var mIdx = 0; mIdx < value.messages.length; mIdx++) {
        var msg = value.messages[mIdx] || {};
        var msgId = String(msg.id || '').trim();

        if (msgId && !claimInboundMessageId(msgId)) {
          summary.duplicatesSkipped++;
          continue;
        }

        var extracted = extractMetaMessageContent_(msg);
        var senderPhone = msg.from || '';
        var classification = classifyCustomerReply(
          extracted.rawText,
          extracted.buttonId,
          config,
          extracted.isTextLike
        );

        var updateResult = withScriptLock_(function () {
          var order = findLatestPendingOrderByPhone(senderPhone, ss);
          if (!order) {
            return { matched: false };
          }

          var ordersSheet = ss.getSheetByName(SHEETS.ORDERS);
          ordersSheet.getRange(order.rowNumber, ORDERS_COL.CONFIRMATION_STATUS).setValue(classification.status);
          ordersSheet.getRange(order.rowNumber, ORDERS_COL.CUSTOMER_REPLY_RAW).setValue(extracted.rawText);

          if (
            classification.status === CONFIRMATION_STATUS.CONFIRMED ||
            classification.status === CONFIRMATION_STATUS.CANCELLED
          ) {
            ordersSheet.getRange(order.rowNumber, ORDERS_COL.WHATSAPP_LINK).setValue('');
          }

          return {
            matched: true,
            orderId: order.orderId,
            rowNumber: order.rowNumber,
            status: classification.status,
            tier: classification.tier
          };
        });

        summary.processedMessages++;
        if (!updateResult.matched) {
          summary.unmatchedSenders++;
        } else {
          summary.updatedRows.push(updateResult);
        }
      }
    }
  }

  return summary;
}

/**
 * Extracts normalized buttonId, verbatim rawText, and text-eligibility flag
 * from a Meta webhook message object.
 *
 * @param {Object} msg
 * @return {{buttonId: string, rawText: string, isTextLike: boolean}}
 */
function extractMetaMessageContent_(msg) {
  var msgType = String(msg.type || '').trim();

  if (msgType === 'interactive' && msg.interactive) {
    if (msg.interactive.button_reply) {
      return {
        buttonId: String(msg.interactive.button_reply.id || '').trim(),
        rawText: String(msg.interactive.button_reply.title || msg.interactive.button_reply.id || '').trim(),
        isTextLike: false
      };
    }
    if (msg.interactive.list_reply) {
      return {
        buttonId: String(msg.interactive.list_reply.id || '').trim(),
        rawText: String(msg.interactive.list_reply.title || msg.interactive.list_reply.id || '').trim(),
        isTextLike: false
      };
    }
  }

  if (msgType === 'button' && msg.button) {
    return {
      buttonId: String(msg.button.payload || '').trim(),
      rawText: String(msg.button.text || msg.button.payload || '').trim(),
      isTextLike: false
    };
  }

  if (msgType === 'text' && msg.text && msg.text.body !== undefined) {
    return {
      buttonId: '',
      rawText: String(msg.text.body).trim(),
      isTextLike: true
    };
  }

  return {
    buttonId: '',
    rawText: '[' + (msgType || 'unknown') + ' message received]',
    isTextLike: false
  };
}

/**
 * 3-tier Roman Urdu / English customer intent classification pipeline:
 *  - Tier A: Deterministic button IDs & normalized exact phrases
 *  - Tier B: Gemini Flash-Lite strict JSON classification
 *  - Tier C: Failsafe -> Needs Review
 *
 * @param {string} rawText
 * @param {string} buttonId
 * @param {Object} config
 * @param {boolean=} optIsTextLike
 * @return {{status: string, tier: string, reason: string}}
 */
function classifyCustomerReply(rawText, buttonId, config, optIsTextLike) {
  var isTextLike = (optIsTextLike === undefined) ? true : Boolean(optIsTextLike);

  // Tier A: Deterministic
  var tierA = classifyDeterministic_(rawText, buttonId);
  if (tierA) {
    return {
      status: tierA,
      tier: 'A_DETERMINISTIC',
      reason: 'Matched deterministic rule'
    };
  }

  // Tier B: Gemini Flash-Lite fallback (only if enabled, API key present, and text-like)
  if (!isTextLike) {
    return {
      status: CONFIRMATION_STATUS.NEEDS_REVIEW,
      tier: 'C_FAILSAFE',
      reason: 'Non-text message requires manual review'
    };
  }

  if (!config || !config.geminiEnabled) {
    return {
      status: CONFIRMATION_STATUS.NEEDS_REVIEW,
      tier: 'C_FAILSAFE',
      reason: 'Gemini fallback disabled'
    };
  }

  var apiKey = getGeminiApiKey();
  if (!apiKey) {
    return {
      status: CONFIRMATION_STATUS.NEEDS_REVIEW,
      tier: 'C_FAILSAFE',
      reason: 'Missing GEMINI_API_KEY'
    };
  }

  return classifyWithGemini_(rawText, apiKey);
}

/**
 * Tier A deterministic classifier.
 * Uses exact normalized phrase matching so multi-clause or ambiguous statements
 * (e.g., "kal bhejna abhi ghar par koi nahi") safely fall through to Tier B.
 *
 * @param {string} rawText
 * @param {string} buttonId
 * @return {string|null}
 */
function classifyDeterministic_(rawText, buttonId) {
  var btn = String(buttonId || '').trim().toUpperCase();
  if (btn === 'CONFIRM_ORDER') {
    return CONFIRMATION_STATUS.CONFIRMED;
  }
  if (btn === 'CANCEL_ORDER') {
    return CONFIRMATION_STATUS.CANCELLED;
  }

  var normalized = String(rawText || '')
    .toLowerCase()
    .replace(/[^\w\s']/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!normalized) {
    return null;
  }

  var cancelPhrases = {
    'no': true,
    'n': true,
    'cancel': true,
    'cancelled': true,
    'canceled': true,
    'nahi': true,
    'nhi': true,
    'na': true,
    'mat bhejen': true,
    'mat bhejo': true,
    'mat bhejna': true,
    'nahi chahiye': true,
    'nhi chahiye': true,
    'cancel kar dein': true,
    'cancel kr dein': true,
    'cancel kar do': true,
    'order cancel': true,
    'dont send': true,
    "don't send": true,
    'do not send': true
  };

  if (cancelPhrases[normalized]) {
    return CONFIRMATION_STATUS.CANCELLED;
  }

  var confirmPhrases = {
    'yes': true,
    'y': true,
    'ok': true,
    'okay': true,
    'ji': true,
    'jee': true,
    'han': true,
    'haan': true,
    'hanji': true,
    'haanji': true,
    'ji haan': true,
    'ji han': true,
    'confirm': true,
    'confirmed': true,
    'bhej dein': true,
    'bhej do': true,
    'bhej dain': true,
    'done': true,
    'theek hai': true,
    'thik hai': true,
    'send': true,
    'send it': true,
    'yes confirm': true,
    'ok confirm': true,
    'ji confirm': true
  };

  if (confirmPhrases[normalized]) {
    return CONFIRMATION_STATUS.CONFIRMED;
  }

  return null;
}

/**
 * Tier B Gemini Flash-Lite classifier with Tier C failsafe for timeouts (>3500ms),
 * HTTP 429 rate limits, invalid JSON, or unexpected responses.
 * Sends API key via x-goog-api-key header (never in URL query string).
 *
 * @param {string} rawText
 * @param {string} apiKey
 * @return {{status: string, tier: string, reason: string}}
 */
function classifyWithGemini_(rawText, apiKey) {
  var startMs = Date.now();
  var prompt =
    'You classify Pakistani Cash-on-Delivery (COD) WhatsApp customer replies in Roman Urdu or English.\n' +
    'Classify the customer reply into exactly ONE intent:\n' +
    '- CONFIRMED: customer unambiguously confirms they want the parcel dispatched now.\n' +
    '- CANCELLED: customer unambiguously cancels or refuses the order.\n' +
    '- NEEDS_REVIEW: customer asks to delay/reschedule ("kal bhejna"), change address/item, asks a question, or is ambiguous.\n\n' +
    'Return ONLY strict JSON matching {"intent": "CONFIRMED" | "CANCELLED" | "NEEDS_REVIEW"}.\n' +
    'Customer reply: ' + JSON.stringify(String(rawText || ''));

  var payload = {
    contents: [
      {
        parts: [{ text: prompt }]
      }
    ],
    generationConfig: {
      responseMimeType: 'application/json',
      temperature: 0
    }
  };

  try {
    var response = UrlFetchApp.fetch(GEMINI_ENDPOINT_BASE_, {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'x-goog-api-key': apiKey
      },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    var elapsedMs = Date.now() - startMs;
    if (elapsedMs > GEMINI_TIMEOUT_BUDGET_MS_) {
      return {
        status: CONFIRMATION_STATUS.NEEDS_REVIEW,
        tier: 'C_FAILSAFE',
        reason: 'Gemini response exceeded 3500ms budget (' + elapsedMs + 'ms)'
      };
    }

    var httpCode = response.getResponseCode();
    if (httpCode === 429) {
      return {
        status: CONFIRMATION_STATUS.NEEDS_REVIEW,
        tier: 'C_FAILSAFE',
        reason: 'Gemini quota/rate limit (HTTP 429)'
      };
    }

    if (httpCode < 200 || httpCode >= 300) {
      return {
        status: CONFIRMATION_STATUS.NEEDS_REVIEW,
        tier: 'C_FAILSAFE',
        reason: 'Gemini HTTP ' + httpCode
      };
    }

    var bodyText = response.getContentText() || '';
    var apiJson = JSON.parse(bodyText);
    var modelText =
      apiJson &&
      apiJson.candidates &&
      apiJson.candidates[0] &&
      apiJson.candidates[0].content &&
      apiJson.candidates[0].content.parts &&
      apiJson.candidates[0].content.parts[0] &&
      apiJson.candidates[0].content.parts[0].text;

    if (!modelText) {
      return {
        status: CONFIRMATION_STATUS.NEEDS_REVIEW,
        tier: 'C_FAILSAFE',
        reason: 'Empty Gemini candidate text'
      };
    }

    var parsedIntentObj = JSON.parse(String(modelText).trim());
    var intent = String(parsedIntentObj && parsedIntentObj.intent || '').trim().toUpperCase();

    if (intent === 'CONFIRMED') {
      return { status: CONFIRMATION_STATUS.CONFIRMED, tier: 'B_GEMINI', reason: 'Gemini CONFIRMED' };
    }
    if (intent === 'CANCELLED') {
      return { status: CONFIRMATION_STATUS.CANCELLED, tier: 'B_GEMINI', reason: 'Gemini CANCELLED' };
    }
    if (intent === 'NEEDS_REVIEW') {
      return { status: CONFIRMATION_STATUS.NEEDS_REVIEW, tier: 'B_GEMINI', reason: 'Gemini NEEDS_REVIEW' };
    }

    return {
      status: CONFIRMATION_STATUS.NEEDS_REVIEW,
      tier: 'C_FAILSAFE',
      reason: 'Unexpected Gemini intent value'
    };
  } catch (err) {
    return {
      status: CONFIRMATION_STATUS.NEEDS_REVIEW,
      tier: 'C_FAILSAFE',
      reason: err && err.message ? err.message : String(err)
    };
  }
}
