/**
 * ============================================================
 * 04_TransactionLog.gs — Transaction Log (Service Use)
 * ============================================================
 * When products are used at a branch (Service Use, Damage, etc.)
 * an entry is added to Transaction_Log and Branch stock decreases.
 * ============================================================
 */

/**
 * 🧴 Opens the Transaction Form Sidebar.
 * Called from Custom Menu → "🧴 Record Service Use".
 */
function showTransactionForm() {
  var html = HtmlService.createTemplateFromFile('TransactionForm')
    .evaluate()
    .setTitle('🧴 Record Service Use')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}


/**
 * Gets stock for a specific Product in a specific Branch.
 * Used for displaying real-time stock in the sidebar.
 * 
 * @param {string} branchName - "Branch_North" or "Branch_South"
 * @param {string} productId - Product ID
 * @returns {number} Branch current stock
 */
function getBranchStockForProduct(branchName, productId) {
  var sheetName = getBranchSheetName(branchName);
  return getStockForProduct(sheetName, productId, CONFIG.COLS.BRANCH.CURRENT_STOCK);
}


/**
 * 📤 Submits a transaction — called from the sidebar form.
 * 
 * @param {Object} formData - {branch, transactionType, productId, quantity, staffName}
 * @returns {Object} {success: true}
 * @throws {Error} If validation fails or insufficient stock
 */
function submitTransaction(formData) {
  // ─── Validation ───
  if (!formData.branch || !formData.productId || !formData.quantity || !formData.staffName) {
    throw new Error('Please fill in all required fields!');
  }

  if (formData.quantity <= 0) {
    throw new Error('Quantity must be greater than 0!');
  }

  // Race condition prevention
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    throw new Error('Another user is updating stock. Please try again shortly.');
  }

  try {
    // Product name lookup
    var productName = getProductNameById(formData.productId);
    if (!productName) {
      throw new Error('Invalid Product ID: "' + formData.productId + '"');
    }

    // Find branch sheet
    var branchSheetName = getBranchSheetName(formData.branch);
    var branchSheet = getSheet(branchSheetName);
    var branchRow = findRowByProductId(branchSheet, formData.productId);

    // Return type increases stock, all others decrease
    var isReturn = (formData.transactionType === 'Return');

    if (!isReturn) {
      // ─── For stock decrease: Check if branch has enough stock ───
      if (branchRow === -1) {
        throw new Error('This product does not exist in ' + formData.branch + ' branch!');
      }

      var currentStock = Number(
        branchSheet.getRange(branchRow, CONFIG.COLS.BRANCH.CURRENT_STOCK).getValue()
      );

      if (currentStock < formData.quantity) {
        throw new Error(
          'Insufficient stock! ' + formData.branch + ' current: ' +
          currentStock + ', Requested: ' + formData.quantity
        );
      }
    }

    // ─── Transaction_Log entry ───
    var transactionSheet = getSheet(CONFIG.SHEETS.TRANSACTION_LOG);
    transactionSheet.appendRow([
      formatDate(new Date()),          // A: Date
      formData.productId,              // B: Product ID
      productName,                     // C: Product Name
      formData.branch,                 // D: Branch
      formData.transactionType,        // E: Transaction Type
      formData.quantity,               // F: Quantity
      formData.staffName               // G: Staff Name
    ]);

    // ─── Dashboard refresh ───
    try {
      refreshDashboard();
    } catch (e) {
      Logger.log('Dashboard refresh failed (non-critical): ' + e.message);
    }

    // ─── Toast ───
    var action = isReturn ? 'returned' : 'used';
    showToast(
      '🧴 ' + productName + ' — ' + formData.quantity + ' units ' + action +
      ' — ' + formData.staffName + ' (' + formData.branch + ')',
      '📋 Transaction Recorded'
    );

    return { success: true };

  } finally {
    lock.releaseLock();
  }
}
