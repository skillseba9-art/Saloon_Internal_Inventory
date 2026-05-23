/**
 * ============================================================
 * 01_SheetSetup.gs — Sheet Structure Enhancement
 * ============================================================
 * Running this file applies data validation, conditional
 * formatting, and protection to all sheets.
 * Only needs to be run once (Custom Menu → Setup).
 * ============================================================
 */

/**
 * 🔧 Initial Setup — Run once only
 * Can be triggered from Custom Menu → ⚙️ Setup (First Time)
 */
function setupSheet() {
  showToast('Setup starting...', '⚙️ Setup');

  try {
    // Step 1: Add Data Validation
    addDataValidation_();
    showToast('✅ Data Validation added', '⚙️ Setup');

    // Step 2: Add Conditional Formatting
    addConditionalFormatting_();
    showToast('✅ Conditional Formatting added', '⚙️ Setup');

    // Step 3: Column header fixes
    fixColumnHeaders_();
    fixTransactionLogHeaders_();
    showToast('✅ Column headers fixed', '⚙️ Setup');

    // Step 4: Inject Formulas (Architectural Upgrade)
    injectFormulas_();
    showToast('✅ Dynamic formulas injected', '⚙️ Setup');

    // Step 5: Install triggers
    installTriggers_();
    showToast('✅ Triggers installed', '⚙️ Setup');

    // Complete!
    SpreadsheetApp.getUi().alert(
      '🎉 Setup Complete!',
      'All validation, formatting, and triggers have been set up.\n\n' +
      'You can now use all features from the Custom Menu.',
      SpreadsheetApp.getUi().ButtonSet.OK
    );

  } catch (e) {
    SpreadsheetApp.getUi().alert(
      '❌ Setup Error!',
      'Error: ' + e.message + '\n\nStack: ' + e.stack,
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}


// ═════════════════════════════════════════════
// 📌 DATA VALIDATION
// ═════════════════════════════════════════════

/**
 * Adds required dropdown validations to all sheets.
 * @private
 */
function addDataValidation_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // --- Order_Request: Status column dropdown ---
  var orderSheet = getSheet(CONFIG.SHEETS.ORDER_REQUEST);
  var statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList([
      CONFIG.STATUS.PENDING,
      CONFIG.STATUS.APPROVED,
      CONFIG.STATUS.REJECTED,
      CONFIG.STATUS.DELIVERED
    ], true)
    .setAllowInvalid(false)
    .setHelpText('Select Status: Pending, Approved, Rejected, or Delivered')
    .build();

  // Apply validation to Status column (row 2 to 100)
  orderSheet.getRange(2, CONFIG.COLS.ORDER.STATUS, 100, 1)
    .setDataValidation(statusRule);

  // --- Order_Request: From Branch dropdown ---
  var branchRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(getBranchList(), true)
    .setAllowInvalid(false)
    .setHelpText('Select a branch')
    .build();

  orderSheet.getRange(2, CONFIG.COLS.ORDER.FROM_BRANCH, 100, 1)
    .setDataValidation(branchRule);

  // --- Order_Request: Product ID dropdown ---
  var masterSheet = getSheet(CONFIG.SHEETS.MASTER_PRODUCTS);
  var productIds = masterSheet.getRange(2, 1, masterSheet.getLastRow() - 1, 1)
    .getValues().flat().filter(function(id) { return id !== ''; });

  var productRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(productIds, true)
    .setAllowInvalid(false)
    .setHelpText('Select a Product ID')
    .build();

  orderSheet.getRange(2, CONFIG.COLS.ORDER.PRODUCT_ID, 100, 1)
    .setDataValidation(productRule);
}


// ═════════════════════════════════════════════
// 🎨 CONDITIONAL FORMATTING
// ═════════════════════════════════════════════

/**
 * Conditional formatting for order status and stock levels.
 * @private
 */
function addConditionalFormatting_() {
  // --- Order_Request: Status color coding ---
  var orderSheet = getSheet(CONFIG.SHEETS.ORDER_REQUEST);
  var statusRange = orderSheet.getRange('G2:G100');

  // Clear existing rules on this sheet
  orderSheet.clearConditionalFormatRules();

  var rules = [];

  // Pending → Yellow
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(CONFIG.STATUS.PENDING)
    .setBackground('#FFF3CD')
    .setFontColor('#856404')
    .setRanges([statusRange])
    .build());

  // Approved → Blue
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(CONFIG.STATUS.APPROVED)
    .setBackground('#CCE5FF')
    .setFontColor('#004085')
    .setRanges([statusRange])
    .build());

  // Delivered → Green
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(CONFIG.STATUS.DELIVERED)
    .setBackground('#D4EDDA')
    .setFontColor('#155724')
    .setRanges([statusRange])
    .build());

  // Rejected → Red
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo(CONFIG.STATUS.REJECTED)
    .setBackground('#F8D7DA')
    .setFontColor('#721C24')
    .setRanges([statusRange])
    .build());

  orderSheet.setConditionalFormatRules(rules);

  // --- HO_Stock: Low stock highlighting ---
  var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
  hoSheet.clearConditionalFormatRules();

  var hoStockRange = hoSheet.getRange('E2:E100'); // Current Stock column
  var hoRules = [];

  // Current Stock <= Reorder Level → Red background
  // Custom formula: E2 <= F2 AND E2 > 0
  hoRules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=AND($E2<=$F2, $E2>0)')
    .setBackground('#F8D7DA')
    .setFontColor('#721C24')
    .setRanges([hoStockRange])
    .build());

  // Current Stock = 0 → Dark red
  hoRules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenNumberEqualTo(0)
    .setBackground('#DC3545')
    .setFontColor('#FFFFFF')
    .setBold(true)
    .setRanges([hoStockRange])
    .build());

  hoSheet.setConditionalFormatRules(hoRules);
}


// ═════════════════════════════════════════════
// 📝 COLUMN HEADER FIXES
// ═════════════════════════════════════════════

/**
 * Typo fix: "Recorder Level" → "Reorder Level"
 * @private
 */
function fixColumnHeaders_() {
  var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
  var headerValue = hoSheet.getRange(1, CONFIG.COLS.HO.REORDER_LEVEL).getValue();
  if (headerValue === 'Recorder Level') {
    hoSheet.getRange(1, CONFIG.COLS.HO.REORDER_LEVEL).setValue('Reorder Level');
  }
}

/**
 * Fixes the headers in Transaction_Log to include Branch column.
 * @private
 */
function fixTransactionLogHeaders_() {
  var sheet = getSheet(CONFIG.SHEETS.TRANSACTION_LOG);
  var headers = ['Date', 'Product ID', 'Product Name', 'Branch', 'Transaction Type', 'Quantity', 'Staff Name'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
}


// ═════════════════════════════════════════════
// 🧠 DYNAMIC FORMULAS INJECTION
// ═════════════════════════════════════════════

/**
 * Injects array formulas for automated stock calculation.
 * This sets up the reactive formula-driven architecture.
 * @private
 */
function injectFormulas_() {
  // --- HO_Stock ---
  var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
  var hoLastRow = hoSheet.getMaxRows();
  if (hoLastRow > 2) {
    hoSheet.getRange('A3:B' + hoLastRow).clearContent();
    hoSheet.getRange('E3:E' + hoLastRow).clearContent();
    hoSheet.getRange('G3:G' + hoLastRow).clearContent();
  }
  
  hoSheet.getRange('A2').setFormula('=ARRAYFORMULA(IF(Master_Products!A2:A="", "", Master_Products!A2:A))');
  hoSheet.getRange('B2').setFormula('=ARRAYFORMULA(IF(Master_Products!A2:A="", "", Master_Products!B2:B))');
  hoSheet.getRange('E2').setFormula('=MAP(A2:A, C2:C, D2:D, LAMBDA(id, open, rec, IF(id="", "", open + rec - SUMIF(Transfer_Log!B:B, id, Transfer_Log!F:F))))');
  hoSheet.getRange('G2').setFormula('=MAP(E2:E, F2:F, LAMBDA(stock, reorder, IF(stock="", "", IF(stock<=0, "🔴 Out of Stock", IF(stock<=reorder, "⚠️ Low Stock", "✅ OK")))))');

  // --- Branch_North ---
  var northSheet = getSheet(CONFIG.SHEETS.BRANCH_NORTH);
  var nLastRow = northSheet.getMaxRows();
  if (nLastRow > 2) {
    northSheet.getRange('A3:B' + nLastRow).clearContent();
    northSheet.getRange('D3:D' + nLastRow).clearContent();
  }
  
  northSheet.getRange('A2').setFormula('=ARRAYFORMULA(IF(Master_Products!A2:A="", "", Master_Products!A2:A))');
  northSheet.getRange('B2').setFormula('=ARRAYFORMULA(IF(Master_Products!A2:A="", "", Master_Products!B2:B))');
  northSheet.getRange('D2').setFormula('=MAP(A2:A, C2:C, LAMBDA(id, open, IF(id="", "", open + SUMIFS(Transfer_Log!F:F, Transfer_Log!B:B, id, Transfer_Log!E:E, "Branch_North") - SUMIFS(Transaction_Log!F:F, Transaction_Log!B:B, id, Transaction_Log!D:D, "Branch_North", Transaction_Log!E:E, "<>Return") + SUMIFS(Transaction_Log!F:F, Transaction_Log!B:B, id, Transaction_Log!D:D, "Branch_North", Transaction_Log!E:E, "Return"))))');

  // --- Branch_South ---
  var southSheet = getSheet(CONFIG.SHEETS.BRANCH_SOUTH);
  var sLastRow = southSheet.getMaxRows();
  if (sLastRow > 2) {
    southSheet.getRange('A3:B' + sLastRow).clearContent();
    southSheet.getRange('D3:D' + sLastRow).clearContent();
  }
  
  southSheet.getRange('A2').setFormula('=ARRAYFORMULA(IF(Master_Products!A2:A="", "", Master_Products!A2:A))');
  southSheet.getRange('B2').setFormula('=ARRAYFORMULA(IF(Master_Products!A2:A="", "", Master_Products!B2:B))');
  southSheet.getRange('D2').setFormula('=MAP(A2:A, C2:C, LAMBDA(id, open, IF(id="", "", open + SUMIFS(Transfer_Log!F:F, Transfer_Log!B:B, id, Transfer_Log!E:E, "Branch_South") - SUMIFS(Transaction_Log!F:F, Transaction_Log!B:B, id, Transaction_Log!D:D, "Branch_South", Transaction_Log!E:E, "<>Return") + SUMIFS(Transaction_Log!F:F, Transaction_Log!B:B, id, Transaction_Log!D:D, "Branch_South", Transaction_Log!E:E, "Return"))))');
}


// ═════════════════════════════════════════════
// ⚡ TRIGGER INSTALLATION
// ═════════════════════════════════════════════

/**
 * Installs required triggers.
 * - Installable onEdit (Order approval detection)
 * - Time-driven (Dashboard refresh, Low stock check)
 * @private
 */
function installTriggers_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  // Delete existing triggers (to avoid duplicates)
  var existingTriggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < existingTriggers.length; i++) {
    var funcName = existingTriggers[i].getHandlerFunction();
    if (funcName === 'onOrderStatusChange' ||
        funcName === 'autoRefreshDashboard' ||
        funcName === 'checkAndAlertLowStock') {
      ScriptApp.deleteTrigger(existingTriggers[i]);
    }
  }

  // Installable onEdit trigger — for detecting Order status changes
  ScriptApp.newTrigger('onOrderStatusChange')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  // Time-driven trigger — Dashboard refresh every hour
  ScriptApp.newTrigger('autoRefreshDashboard')
    .timeBased()
    .everyHours(1)
    .create();

  // Time-driven trigger — Daily low stock check at 9 AM
  ScriptApp.newTrigger('checkAndAlertLowStock')
    .timeBased()
    .everyDays(1)
    .atHour(9)
    .create();
}
