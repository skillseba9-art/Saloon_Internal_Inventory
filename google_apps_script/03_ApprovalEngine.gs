/**
 * ============================================================
 * 03_ApprovalEngine.gs — Approval & Auto Stock Update
 * ============================================================
 * This is the most critical module in the project.
 * 
 * When Status changes in the Order_Request sheet:
 *   - "Approved" → HO stock decreases, Branch stock increases, Transfer_Log entry
 *   - "Delivered" → HO Remarks = "Stock sent"
 *   - "Rejected" → HO Remarks = "Order rejected"
 * 
 * Works via installable onEdit trigger.
 * ============================================================
 */

/**
 * ⚡ Installable onEdit Trigger Handler
 * Fires when the Status column is edited in the Order_Request sheet.
 * 
 * @param {GoogleAppsScript.Events.SheetsOnEdit} e - Edit event object
 */
function onOrderStatusChange(e) {
  // Guard: Return if event object is missing
  if (!e || !e.range) return;

  var sheet = e.range.getSheet();
  var sheetName = sheet.getName();

  // Only works on the Order_Request sheet
  if (sheetName !== CONFIG.SHEETS.ORDER_REQUEST) return;

  var editedRow = e.range.getRow();
  var editedCol = e.range.getColumn();

  // Only when Status column (G = 7) is edited
  if (editedCol !== CONFIG.COLS.ORDER.STATUS) return;

  // Ignore header row edits
  if (editedRow <= 1) return;

  var newStatus = e.range.getValue();
  var oldStatus = e.oldValue;

  // If same value → ignore
  if (newStatus === oldStatus) return;

  // ─── Action based on Status ───
  try {
    switch (newStatus) {
      case CONFIG.STATUS.APPROVED:
        processApproval_(sheet, editedRow, oldStatus);
        break;

      case CONFIG.STATUS.DELIVERED:
        processDelivery_(sheet, editedRow);
        break;

      case CONFIG.STATUS.REJECTED:
        processRejection_(sheet, editedRow);
        break;

      case CONFIG.STATUS.PENDING:
        // Reset remarks when reverting to Pending
        sheet.getRange(editedRow, CONFIG.COLS.ORDER.HO_REMARKS)
          .setValue(CONFIG.REMARKS.WAITING);
        break;
    }
  } catch (error) {
    // Revert status on error
    Logger.log('ApprovalEngine Error: ' + error.message);
    showToast('❌ Error: ' + error.message, '⚠️ Approval Error', 10);

    // Status revert
    if (oldStatus) {
      e.range.setValue(oldStatus);
    }
  }
}


// ═════════════════════════════════════════════
// ✅ APPROVAL PROCESSING
// ═════════════════════════════════════════════

/**
 * When status changes to "Approved":
 * 1. Check HO stock
 * 2. Decrease HO stock
 * 3. Increase Branch stock
 * 4. Add Transfer_Log entry
 * 5. Refresh Dashboard
 * 
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Order_Request sheet
 * @param {number} row - Edited row number
 * @param {string} oldStatus - Previous status
 * @private
 */
function processApproval_(sheet, row, oldStatus) {
  // Race condition prevention
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000); // 10 sec timeout
  } catch (e) {
    throw new Error('Another user is currently updating stock. Please try again shortly.');
  }

  try {
    // ─── Read order data ───
    var orderData = getOrderRowData_(sheet, row);

    // ─── Already approved check ───
    if (oldStatus === CONFIG.STATUS.APPROVED) {
      throw new Error('This order is already Approved! Cannot approve again.');
    }

    // ─── Check HO Stock ───
    var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
    var hoRow = findRowByProductId(hoSheet, orderData.productId);

    if (hoRow === -1) {
      throw new Error('Product "' + orderData.productId + '" not found in HO_Stock!');
    }

    var currentHOStock = Number(hoSheet.getRange(hoRow, CONFIG.COLS.HO.CURRENT_STOCK).getValue());

    // Insufficient stock check
    if (currentHOStock < orderData.quantity) {
      // Status revert to Pending
      sheet.getRange(row, CONFIG.COLS.ORDER.STATUS).setValue(CONFIG.STATUS.PENDING);
      sheet.getRange(row, CONFIG.COLS.ORDER.HO_REMARKS).setValue(
        CONFIG.REMARKS.INSUFFICIENT + ' (HO: ' + currentHOStock + ', Requested: ' + orderData.quantity + ')'
      );
      showToast(
        '⚠️ Insufficient HO stock! ' + orderData.productName +
        ' — HO: ' + currentHOStock + ', Requested: ' + orderData.quantity,
        '❌ Insufficient Stock', 10
      );
      return; // Don't throw — we handled it gracefully
    }

    // ─── Step 1: Calculate new stock for Toast only (Formulas update sheet) ───
    var newHOStock = currentHOStock - orderData.quantity;

    // ─── Step 3: Transfer_Log entry ───
    addTransferLogEntry_(orderData);

    // ─── Step 4: HO Remarks update ───
    sheet.getRange(row, CONFIG.COLS.ORDER.HO_REMARKS).setValue(CONFIG.REMARKS.READY);

    // ─── Step 5: Dashboard refresh ───
    try {
      refreshDashboard();
    } catch (e) {
      Logger.log('Dashboard refresh failed (non-critical): ' + e.message);
    }

    // ─── Success Toast ───
    showToast(
      '✅ Approved! ' + orderData.productName + ' (' + orderData.quantity + ' units) → ' +
      orderData.fromBranch + '\nHO: ' + currentHOStock + ' → ' + newHOStock,
      '✅ Order Approved', 8
    );

  } finally {
    lock.releaseLock();
  }
}


// ═════════════════════════════════════════════
// 📦 DELIVERY PROCESSING
// ═════════════════════════════════════════════

/**
 * When status changes to "Delivered":
 * Only updates HO Remarks = "Stock sent" (stock already moved at Approved step)
 * 
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row
 * @private
 */
function processDelivery_(sheet, row) {
  sheet.getRange(row, CONFIG.COLS.ORDER.HO_REMARKS).setValue(CONFIG.REMARKS.SENT);

  var orderData = getOrderRowData_(sheet, row);
  showToast(
    '📦 Delivered! ' + orderData.productName + ' → ' + orderData.fromBranch,
    '📦 Delivery Confirmed'
  );
}


// ═════════════════════════════════════════════
// ❌ REJECTION PROCESSING
// ═════════════════════════════════════════════

/**
 * When status changes to "Rejected":
 * Updates HO Remarks = "Order rejected"
 * 
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row
 * @private
 */
function processRejection_(sheet, row) {
  sheet.getRange(row, CONFIG.COLS.ORDER.HO_REMARKS).setValue(CONFIG.REMARKS.REJECTED);

  var orderData = getOrderRowData_(sheet, row);
  showToast(
    '❌ Rejected: ' + orderData.productName + ' — ' + orderData.fromBranch,
    '❌ Order Rejected'
  );
}


// ═════════════════════════════════════════════
// 🔧 HELPER FUNCTIONS
// ═════════════════════════════════════════════

/**
 * Reads all data from a single row of the Order_Request sheet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} row - Row number
 * @returns {Object} Order data object
 * @private
 */
function getOrderRowData_(sheet, row) {
  var rowData = sheet.getRange(row, 1, 1, 8).getValues()[0];
  return {
    date: rowData[0],
    requestId: rowData[1],
    fromBranch: rowData[2],
    productId: rowData[3],
    productName: rowData[4],
    quantity: Number(rowData[5]),
    status: rowData[6],
    remarks: rowData[7]
  };
}


/**
 * Adds a new entry to the Transfer_Log.
 * @param {Object} orderData - Order data
 * @private
 */
function addTransferLogEntry_(orderData) {
  var transferSheet = getSheet(CONFIG.SHEETS.TRANSFER_LOG);
  var newRow = [
    formatDate(new Date()),        // A: Transfer Date
    orderData.productId,           // B: Product ID
    orderData.productName,         // C: Product Name
    'HO',                          // D: From Branch (always HO)
    orderData.fromBranch,          // E: To Branch
    orderData.quantity,            // F: Quantity
    getCurrentUserEmail()          // G: Approved By
  ];
  transferSheet.appendRow(newRow);
}



