/**
 * ============================================================
 * 06_Alerts.gs — Email Notifications & Alerts
 * ============================================================
 * Low stock alert, new order notification, approval notification.
 * Email sending is optional — enable by setting CONFIG.EMAIL.SEND_ALERTS = true.
 * ============================================================
 */

/**
 * ⚠️ Checks low stock and sends alerts.
 * Auto-runs daily via time-driven trigger.
 * Can also be triggered manually from Custom Menu.
 */
function checkAndAlertLowStock() {
  var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
  var lastRow = hoSheet.getLastRow();
  if (lastRow <= 1) return;

  var data = hoSheet.getRange(2, 1, lastRow - 1, 7).getValues();
  var lowStockItems = [];
  var outOfStockItems = [];

  for (var i = 0; i < data.length; i++) {
    var productId = data[i][0];
    var productName = data[i][1];
    var currentStock = Number(data[i][4]); // Column E
    var reorderLevel = Number(data[i][5]); // Column F

    if (!productId) continue;

    // Alert column update
    var alertText = '✅ OK';
    if (currentStock <= 0) {
      alertText = '🔴 Out of Stock';
      outOfStockItems.push(productName + ' (Stock: 0)');
    } else if (currentStock <= reorderLevel) {
      alertText = '⚠️ Low Stock';
      lowStockItems.push(productName + ' (Stock: ' + currentStock + ', Min: ' + reorderLevel + ')');
    }
    hoSheet.getRange(i + 2, CONFIG.COLS.HO.ALERT).setValue(alertText);
  }

  // ─── Email alert (if enabled) ───
  if (CONFIG.EMAIL.SEND_ALERTS && CONFIG.EMAIL.HO_EMAIL) {
    if (lowStockItems.length > 0 || outOfStockItems.length > 0) {
      sendLowStockEmail_(lowStockItems, outOfStockItems);
    }
  }

  // ─── Result summary ───
  var totalAlerts = lowStockItems.length + outOfStockItems.length;
  if (totalAlerts > 0) {
    showToast(
      '⚠️ ' + totalAlerts + ' product(s) have low stock!\n' +
      'Out of Stock: ' + outOfStockItems.length + '\n' +
      'Low Stock: ' + lowStockItems.length,
      '⚠️ Stock Alert', 10
    );
  } else {
    showToast('✅ All products have sufficient stock!', '✅ Stock OK');
  }
}


/**
 * ⚠️ Shows Low Stock items (UI alert).
 * Called from Custom Menu → "⚠️ View Low Stock Items".
 */
function viewLowStockItems() {
  var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
  var lastRow = hoSheet.getLastRow();
  if (lastRow <= 1) {
    SpreadsheetApp.getUi().alert('📦 No products found.');
    return;
  }

  var data = hoSheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var alerts = [];

  for (var i = 0; i < data.length; i++) {
    var currentStock = Number(data[i][4]);
    var reorderLevel = Number(data[i][5]);

    if (currentStock <= reorderLevel && data[i][0]) {
      var icon = currentStock <= 0 ? '🔴' : '⚠️';
      alerts.push(icon + ' ' + data[i][1] + ' — Stock: ' + currentStock + ' (Min: ' + reorderLevel + ')');
    }
  }

  if (alerts.length === 0) {
    SpreadsheetApp.getUi().alert('✅ All products have sufficient stock!');
  } else {
    SpreadsheetApp.getUi().alert(
      '⚠️ Low Stock Products (' + alerts.length + ')',
      alerts.join('\n'),
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  }
}


// ═════════════════════════════════════════════
// 📧 EMAIL FUNCTIONS
// ═════════════════════════════════════════════

/**
 * Sends a low stock alert email.
 * @param {string[]} lowStockItems
 * @param {string[]} outOfStockItems
 * @private
 */
function sendLowStockEmail_(lowStockItems, outOfStockItems) {
  var subject = '⚠️ Saloon Inventory — Low Stock Alert (' + formatDate(new Date()) + ')';

  var body = '📦 Saloon Inventory Management System\n';
  body += '━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n';

  if (outOfStockItems.length > 0) {
    body += '🔴 OUT OF STOCK:\n';
    body += outOfStockItems.map(function(item) { return '  • ' + item; }).join('\n');
    body += '\n\n';
  }

  if (lowStockItems.length > 0) {
    body += '⚠️ LOW STOCK:\n';
    body += lowStockItems.map(function(item) { return '  • ' + item; }).join('\n');
    body += '\n\n';
  }

  body += '━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n';
  body += 'This is an automated alert from Saloon Inventory System.';

  try {
    MailApp.sendEmail(CONFIG.EMAIL.HO_EMAIL, subject, body);
    Logger.log('Low stock email sent to: ' + CONFIG.EMAIL.HO_EMAIL);
  } catch (e) {
    Logger.log('Failed to send low stock email: ' + e.message);
  }
}


/**
 * Sends a notification email for new orders.
 * @param {string} requestId
 * @param {Object} formData
 * @param {string} productName
 */
function sendOrderNotification(requestId, formData, productName) {
  if (!CONFIG.EMAIL.SEND_ALERTS || !CONFIG.EMAIL.HO_EMAIL) return;

  var subject = '📝 New Order Request — ' + requestId;
  var body = '📦 Saloon Inventory — New Order\n';
  body += '━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n\n';
  body += '📋 Request ID: ' + requestId + '\n';
  body += '🏪 Branch: ' + formData.branch + '\n';
  body += '📦 Product: ' + productName + ' (' + formData.productId + ')\n';
  body += '🔢 Quantity: ' + formData.quantity + '\n';
  body += '📝 Remarks: ' + (formData.remarks || 'N/A') + '\n';
  body += '📅 Date: ' + formatDate(new Date()) + '\n\n';
  body += '⏳ Status: PENDING — Approval required\n\n';
  body += '━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n';
  body += 'Please review and approve/reject this order in the Order_Request sheet.';

  try {
    MailApp.sendEmail(CONFIG.EMAIL.HO_EMAIL, subject, body);
  } catch (e) {
    Logger.log('Failed to send order notification: ' + e.message);
  }
}
