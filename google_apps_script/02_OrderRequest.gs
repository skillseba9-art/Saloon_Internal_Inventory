/**
 * ============================================================
 * 02_OrderRequest.gs — Order Request System
 * ============================================================
 * Branch Manager submits new order requests via sidebar form.
 * Adds a new row to the Order_Request sheet with status = "Pending".
 * ============================================================
 */

/**
 * 📝 Opens the Order Request Sidebar.
 * Called from Custom Menu → "📝 New Order Request".
 */
function showOrderForm() {
  var html = HtmlService.createTemplateFromFile('OrderForm')
    .evaluate()
    .setTitle('📝 New Order Request')
    .setWidth(320);
  SpreadsheetApp.getUi().showSidebar(html);
}


/**
 * Gets HO Stock for a specific Product (displayed in sidebar).
 * @param {string} productId - Product ID, e.g., "PRD-001"
 * @returns {number} Current HO stock
 */
function getHOStockForProduct(productId) {
  return getStockForProduct(
    CONFIG.SHEETS.HO_STOCK,
    productId,
    CONFIG.COLS.HO.CURRENT_STOCK
  );
}


/**
 * 📤 Submits a new Order — called from the sidebar form.
 * @param {Object} formData - {branch, productId, quantity, remarks}
 * @returns {Object} {success: true, requestId: "REQ-XXX"}
 * @throws {Error} If validation fails
 */
function submitOrder(formData) {
  // ─── Validation ───
  if (!formData.branch || !formData.productId || !formData.quantity) {
    throw new Error('Please fill in all required fields!');
  }

  if (formData.quantity <= 0) {
    throw new Error('Quantity must be greater than 0!');
  }

  // Branch validate
  if (!CONFIG.BRANCH_MAP[formData.branch]) {
    throw new Error('Invalid branch: "' + formData.branch + '"');
  }

  // Product validate
  var productName = getProductNameById(formData.productId);
  if (!productName) {
    throw new Error('Invalid Product ID: "' + formData.productId + '"');
  }

  // ─── Generate Request ID ───
  var requestId = generateRequestId();

  // ─── Add to Order_Request sheet ───
  var sheet = getSheet(CONFIG.SHEETS.ORDER_REQUEST);
  var newRow = [
    formatDate(new Date()),             // A: Date
    requestId,                          // B: Request ID
    formData.branch,                    // C: From Branch
    formData.productId,                 // D: Product ID
    productName,                        // E: Product Name
    formData.quantity,                  // F: Quantity
    CONFIG.STATUS.PENDING,              // G: Status
    CONFIG.REMARKS.WAITING              // H: HO Remarks
  ];

  sheet.appendRow(newRow);

  // ─── Toast notification ───
  showToast(
    '📝 New Order! ' + requestId + ' — ' + productName + 
    ' (' + formData.quantity + ' units) — ' + formData.branch,
    '📦 New Order'
  );

  // ─── Email notification (if enabled) ───
  if (CONFIG.EMAIL.SEND_ALERTS && CONFIG.EMAIL.HO_EMAIL) {
    try {
      sendOrderNotification(requestId, formData, productName);
    } catch (e) {
      // Order still submits even if email fails
      Logger.log('Email send failed: ' + e.message);
    }
  }

  return {
    success: true,
    requestId: requestId
  };
}


/**
 * 📋 Shows a list of all Pending Orders.
 * Called from Custom Menu → "📋 View Pending Orders".
 */
function viewPendingOrders() {
  var sheet = getSheet(CONFIG.SHEETS.ORDER_REQUEST);
  var lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    SpreadsheetApp.getUi().alert('📋 No orders found.');
    return;
  }

  var data = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  var pendingOrders = [];

  for (var i = 0; i < data.length; i++) {
    if (data[i][6] === CONFIG.STATUS.PENDING) { // Status column (G, index 6)
      pendingOrders.push(
        '• ' + data[i][1] + ' | ' + data[i][4] + ' (' + data[i][5] + ' units) | ' + data[i][2]
      );
    }
  }

  if (pendingOrders.length === 0) {
    SpreadsheetApp.getUi().alert('✅ No Pending orders!');
  } else {
    SpreadsheetApp.getUi().alert(
      '📋 Pending Orders (' + pendingOrders.length + ')',
      pendingOrders.join('\n'),
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}
