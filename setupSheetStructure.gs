/**
 * Idempotent sheet scaffolding for the COD WhatsApp Order Confirmation &
 * 1-Second Profit/RTO Demo System.
 *
 * Note: All constants in this file are function-scoped so they never collide
 * with shared top-level constants in utils.gs inside Apps Script's shared V8
 * global namespace.
 */

/**
 * Initializes or repairs the Config, Orders, and Dashboard tabs idempotently.
 * Safe to run repeatedly on an existing workbook without overwriting user data.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet=} optSpreadsheet Optional spreadsheet instance.
 * @return {Object} Summary of initialized sheet names.
 */
function setupSheetStructure(optSpreadsheet) {
  var ss = optSpreadsheet || SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No active spreadsheet available for setupSheetStructure.');
  }

  // Create Config first so cross-sheet formulas in Orders/Dashboard resolve cleanly.
  setupConfigTab_(ss);
  setupOrdersTab_(ss);
  setupDashboardTab_(ss);

  // Order tabs to match PRD: Tab 1 = Orders, Tab 2 = Dashboard, Tab 3 = Config.
  reorderTabs_(ss, ['Orders', 'Dashboard', 'Config']);

  // Remove the default empty "Sheet1" if it exists and contains no data.
  removeEmptyDefaultSheet_(ss, 'Sheet1');

  SpreadsheetApp.flush();

  return {
    ok: true,
    sheets: ['Orders', 'Dashboard', 'Config']
  };
}

/**
 * Ensures a sheet with the given name exists and returns it.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} name
 * @return {GoogleAppsScript.Spreadsheet.Sheet}
 */
function getOrCreateSheet_(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

/**
 * Reorders tabs according to the orderedNames array (1-based positions).
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string[]} orderedNames
 */
function reorderTabs_(ss, orderedNames) {
  for (var i = 0; i < orderedNames.length; i++) {
    var sheet = ss.getSheetByName(orderedNames[i]);
    if (sheet) {
      ss.setActiveSheet(sheet);
      ss.moveActiveSheet(i + 1);
    }
  }
}

/**
 * Deletes the default sheet only if it exists and is completely empty.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 * @param {string} sheetName
 */
function removeEmptyDefaultSheet_(ss, sheetName) {
  var defaultSheet = ss.getSheetByName(sheetName);
  if (!defaultSheet) {
    return;
  }
  if (ss.getSheets().length <= 1) {
    return;
  }
  if (defaultSheet.getLastRow() === 0 && defaultSheet.getLastColumn() === 0) {
    ss.deleteSheet(defaultSheet);
  }
}

/**
 * Builds and formats Tab 3: Config (Settings & Parameter Defaults).
 * Preserves existing non-empty user values in B2:B8 on re-runs.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function setupConfigTab_(ss) {
  var sheet = getOrCreateSheet_(ss, 'Config');
  sheet.setFrozenRows(1);

  var headers = [['Parameter', 'Value', 'Purpose']];
  sheet.getRange('A1:C1')
    .setValues(headers)
    .setBackground('#1F2937')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');

  var rows = [
    ['Brand Name', 'Zayra Apparel PK', 'Injectable brand name for WhatsApp confirmation messages'],
    ['Default Forward Courier Fee', 220, 'Standard outbound shipping charge in PKR'],
    ['Default RTO Penalty', 380, 'Reverse logistics and return handling loss in PKR'],
    ['Meta Utility Message Cost', 4.15, 'WhatsApp Cloud API utility rate per message in PKR'],
    ['Demo Test Recipient Phone', '923xxxxxxxxx', 'Verified target phone number for live demo simulations'],
    ['Gemini Fallback Enabled', true, 'Toggle switch for AI Roman Urdu intent classification'],
    ['WhatsApp_Mode', 'STARTER_WAME', 'Operating mode toggle: STARTER_WAME ($0 manual 1-tap wa.me links) vs. PRO_CLOUD_API (hands-free Meta Cloud API + Gemini webhook)']
  ];

  // Read existing B2:B8 values to preserve merchant/demo customizations.
  var existingValues = sheet.getRange('B2:B8').getValues();

  for (var i = 0; i < rows.length; i++) {
    var rowNum = i + 2;
    sheet.getRange(rowNum, 1).setValue(rows[i][0]).setFontWeight('bold');
    sheet.getRange(rowNum, 3).setValue(rows[i][2]).setFontColor('#4B5563');

    var currentVal = existingValues[i][0];
    var hasExisting = currentVal !== '' && currentVal !== null && currentVal !== undefined;
    if (!hasExisting) {
      sheet.getRange(rowNum, 2).setValue(rows[i][1]);
    }
  }

  // Format value cells cleanly (B6 as plain text '@' to prevent scientific notation).
  sheet.getRange('B3:B4').setNumberFormat('#,##0');
  sheet.getRange('B5').setNumberFormat('0.00');
  sheet.getRange('B6').setNumberFormat('@');
  sheet.getRange('B2:B8').setBackground('#F9FAFB').setHorizontalAlignment('left');

  // Strict validations on B7 (Gemini toggle) and B8 (WhatsApp_Mode).
  var geminiRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['TRUE', 'FALSE'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('B7').setDataValidation(geminiRule);

  var modeRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['STARTER_WAME', 'PRO_CLOUD_API'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange('B8').setDataValidation(modeRule).setFontWeight('bold');

  // Security governance note in row 10.
  sheet.getRange('A10').setValue('Security Note').setFontWeight('bold').setFontColor('#991B1B');
  sheet.getRange('B10:C10').setValues([[
    'Script Properties Only',
    'Never place META_TOKEN, PHONE_NUMBER_ID, VERIFY_TOKEN, or GEMINI_API_KEY in sheet cells. Use menu: COD Automation > Setup / Verify Script Properties.'
  ]]).setFontColor('#7F1D1D').setBackground('#FEF2F2');

  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 210);
  sheet.setColumnWidth(3, 520);
}

/**
 * Builds and formats Tab 1: Orders (Operational Ledger, Columns A-P).
 * Never pre-fills formulas into empty rows so getLastRow()/appendRow() remain accurate.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function setupOrdersTab_(ss) {
  var sheet = getOrCreateSheet_(ss, 'Orders');
  sheet.setFrozenRows(1);

  var headers = [[
    'Order_ID',
    'Timestamp',
    'Customer_Name',
    'Phone_Normalized',
    'City',
    'Product_SKU',
    'Sale_Price_PKR',
    'Product_Cost_PKR',
    'Forward_Courier_PKR',
    'RTO_Penalty_PKR',
    'WA_Msg_ID',
    'Confirmation_Status',
    'Customer_Reply_Raw',
    'Delivery_Status',
    'Net_Profit_PKR',
    'WhatsApp_Link'
  ]];

  sheet.getRange('A1:P1')
    .setValues(headers)
    .setBackground('#111827')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold')
    .setHorizontalAlignment('left');

  var maxValidationRows = 999; // Rows 2..1000

  // Plain-text formatting prevents E.164 phone numbers from turning into 9.23E+11.
  sheet.getRange(2, 2, maxValidationRows, 1).setNumberFormat('@');  // B: Timestamp
  sheet.getRange(2, 4, maxValidationRows, 1).setNumberFormat('@');  // D: Phone_Normalized
  sheet.getRange(2, 11, maxValidationRows, 1).setNumberFormat('@'); // K: WA_Msg_ID
  sheet.getRange(2, 16, maxValidationRows, 1).setNumberFormat('@'); // P: WhatsApp_Link

  // PKR numeric columns.
  sheet.getRange(2, 7, maxValidationRows, 4).setNumberFormat('#,##0');  // G:J
  sheet.getRange(2, 15, maxValidationRows, 1).setNumberFormat('#,##0'); // O: Net_Profit_PKR

  // Dropdown validations on L (Confirmation_Status) and N (Delivery_Status).
  var confirmationRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Pending', 'Confirmed', 'Cancelled', 'Needs Review'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 12, maxValidationRows, 1).setDataValidation(confirmationRule);

  var deliveryRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Awaiting Dispatch', 'In Transit', 'Delivered', 'Returned (RTO)'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 14, maxValidationRows, 1).setDataValidation(deliveryRule);

  // Idempotently replace conditional formatting rules on Orders!L2:L1000.
  var statusRange = sheet.getRange(2, 12, maxValidationRows, 1);
  var cfRules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Confirmed')
      .setBackground('#D9EAD3')
      .setFontColor('#274E13')
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Cancelled')
      .setBackground('#F4CCCC')
      .setFontColor('#783F04')
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Needs Review')
      .setBackground('#FFF2CC')
      .setFontColor('#7F6000')
      .setRanges([statusRange])
      .build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('Pending')
      .setBackground('#CFE2F3')
      .setFontColor('#0B5394')
      .setRanges([statusRange])
      .build()
  ];
  sheet.clearConditionalFormatRules();
  sheet.setConditionalFormatRules(cfRules);

  // Repair Net_Profit_PKR formula ONLY for existing populated rows (never empty rows).
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    var formulaRange = sheet.getRange(2, 15, lastRow - 1, 1);
    var existingFormulas = formulaRange.getFormulas();
    for (var r = 0; r < existingFormulas.length; r++) {
      if (!existingFormulas[r][0]) {
        var sheetRow = r + 2;
        sheet.getRange(sheetRow, 15).setFormula(
          '=IF(L' + sheetRow + '="Cancelled", 0, IF(N' + sheetRow + '="Returned (RTO)", -J' + sheetRow + ', G' + sheetRow + '-H' + sheetRow + '-I' + sheetRow + '))'
        );
      }
    }
  }

  var widths = [110, 155, 160, 145, 115, 175, 115, 115, 130, 115, 165, 145, 220, 145, 125, 260];
  for (var c = 0; c < widths.length; c++) {
    sheet.setColumnWidth(c + 1, widths[c]);
  }
}

/**
 * Builds and formats Tab 2: Dashboard (1-Second Hisab-Kitab Executive View).
 * Implements all 10 PRD 3.2 metric formulas including the wamid.* cost filter.
 *
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss
 */
function setupDashboardTab_(ss) {
  var sheet = getOrCreateSheet_(ss, 'Dashboard');
  sheet.setHiddenGridlines(true);

  // Title banner
  sheet.getRange('A1:D1').setBackground('#0F172A').setFontColor('#FFFFFF');
  sheet.getRange('A1').setValue('1-Second Hisab-Kitab Executive Dashboard').setFontSize(14).setFontWeight('bold');
  sheet.getRange('C1').setValue('Brand:').setFontWeight('bold').setHorizontalAlignment('right');
  sheet.getRange('D1').setFormula('=Config!B2').setFontWeight('bold');

  // Active mode strip
  sheet.getRange('A2:D2').setBackground('#E2E8F0');
  sheet.getRange('A2').setValue('Active WhatsApp Mode:').setFontWeight('bold');
  sheet.getRange('B2').setFormula('=Config!B8').setFontWeight('bold').setFontColor('#0F172A');
  sheet.getRange('C2').setValue('RTO Penalty Baseline (PKR):').setHorizontalAlignment('right');
  sheet.getRange('D2').setFormula('=Config!B4').setNumberFormat('"PKR "#,##0');

  // KPI Table Headers
  sheet.getRange('A4:D4')
    .setValues([['Executive KPI Metric', 'Value', 'Secondary / Rate', 'Purpose']])
    .setBackground('#1E293B')
    .setFontColor('#FFFFFF')
    .setFontWeight('bold');

  var kpiRows = [
    [
      'Total Orders Received',
      '=COUNTA(Orders!A2:A)',
      '',
      'Aggregate order pipeline volume',
      '#,##0',
      ''
    ],
    [
      'Confirmed Orders & Rate',
      '=COUNTIF(Orders!L2:L, "Confirmed")',
      '=IFERROR(COUNTIF(Orders!L2:L, "Confirmed") / COUNTA(Orders!A2:A), 0)',
      'Validated, shippable orders and confirmation percentage',
      '#,##0',
      '0.0%'
    ],
    [
      'Pre-Dispatch Cancellations',
      '=COUNTIF(Orders!L2:L, "Cancelled")',
      '',
      'Unshipped cancellations (direct RTO saves)',
      '#,##0',
      ''
    ],
    [
      'Courier Loss Avoided',
      '=COUNTIF(Orders!L2:L, "Cancelled") * Config!B4',
      '',
      'Capital protected by preventing RTO shipping fees',
      '"PKR "#,##0',
      ''
    ],
    [
      'Pending / Needs Review',
      '=COUNTIF(Orders!L2:L, "Pending") + COUNTIF(Orders!L2:L, "Needs Review")',
      '',
      'Queue requiring automated or manual intervention',
      '#,##0',
      ''
    ],
    [
      'Delivered Orders Revenue',
      '=SUMIFS(Orders!G2:G, Orders!N2:N, "Delivered")',
      '',
      'Gross realized cash inflow',
      '"PKR "#,##0',
      ''
    ],
    [
      'Confirmed Pipeline Value',
      '=SUMIFS(Orders!G2:G, Orders!L2:L, "Confirmed", Orders!N2:N, "<>Returned (RTO)")',
      '',
      'Expected dispatch cash pipeline',
      '"PKR "#,##0',
      ''
    ],
    [
      'Realized RTO Losses',
      '=SUMIFS(Orders!O2:O, Orders!N2:N, "Returned (RTO)")',
      '',
      'Net negative capital impact from return fees',
      '"PKR "#,##0',
      ''
    ],
    [
      'Net Realized Profit',
      '=SUM(Orders!O2:O)',
      '',
      'True programmatic bottom line (COGS + Courier adjusted)',
      '"PKR "#,##0',
      ''
    ],
    [
      'Meta API Running Cost',
      '=COUNTIF(Orders!K2:K, "wamid.*") * Config!B5',
      '',
      'Utility messaging expense strictly for PRO_CLOUD_API dispatches (STARTER_WAME evaluates to PKR 0)',
      '"PKR "#,##0.00',
      ''
    ]
  ];

  for (var i = 0; i < kpiRows.length; i++) {
    var r = i + 5;
    var row = kpiRows[i];
    sheet.getRange(r, 1).setValue(row[0]).setFontWeight('bold');
    sheet.getRange(r, 2).setFormula(row[1]).setNumberFormat(row[4]).setFontWeight('bold').setFontSize(11);

    if (row[2]) {
      sheet.getRange(r, 3).setFormula(row[2]).setNumberFormat(row[5]).setFontWeight('bold');
    } else {
      sheet.getRange(r, 3).setValue('');
    }

    sheet.getRange(r, 4).setValue(row[3]).setFontColor('#475569');

    var bg = (i % 2 === 0) ? '#FFFFFF' : '#F8FAFC';
    sheet.getRange(r, 1, 1, 4).setBackground(bg);
  }

  // Highlight Net Realized Profit and Courier Loss Avoided rows lightly.
  sheet.getRange('A8:D8').setBackground('#ECFDF5');   // Courier Loss Avoided
  sheet.getRange('A13:D13').setBackground('#EFF6FF'); // Net Realized Profit

  sheet.setColumnWidth(1, 240);
  sheet.setColumnWidth(2, 160);
  sheet.setColumnWidth(3, 140);
  sheet.setColumnWidth(4, 460);
}
