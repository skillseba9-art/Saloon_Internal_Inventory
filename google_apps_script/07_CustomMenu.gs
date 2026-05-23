/**
 * ============================================================
 * 07_CustomMenu.gs — Custom Menu & onOpen
 * ============================================================
 * Creates a custom menu when Google Sheets is opened.
 * All features can be accessed from here.
 * ============================================================
 */

/**
 * 🚀 Creates Custom Menu when spreadsheet opens.
 * This is a simple trigger — runs automatically.
 */
function onOpen() {
  var ui = SpreadsheetApp.getUi();

  ui.createMenu('📦 Saloon Inventory')

    // ─── Order Section ───
    .addItem('📝 New Order Request', 'showOrderForm')
    .addItem('📋 View Pending Orders', 'viewPendingOrders')

    .addSeparator()

    // ─── Transaction Section ───
    .addItem('🧴 Record Service Use', 'showTransactionForm')

    .addSeparator()

    // ─── Dashboard & Reports ───
    .addItem('📊 Refresh Dashboard', 'refreshDashboard')
    .addItem('⚠️ View Low Stock Items', 'viewLowStockItems')
    .addItem('🔔 Check Stock Alerts', 'checkAndAlertLowStock')

    .addSeparator()

    // ─── Setup ───
    .addItem('⚙️ Setup (First Time)', 'setupSheet')
    .addItem('ℹ️ About', 'showAbout')

    .addToUi();
}


/**
 * ℹ️ Shows the About dialog.
 */
function showAbout() {
  var ui = SpreadsheetApp.getUi();
  ui.alert(
    '📦 Saloon Inventory Management System',
    'Version: 1.0.0\n' +
    'Type: Google Apps Script Automation\n\n' +
    '✨ Features:\n' +
    '• 📝 Order Request System (Sidebar Form)\n' +
    '• ✅ Auto Approval & Stock Update\n' +
    '• 🧴 Service Use Tracking\n' +
    '• 📊 Live Dashboard\n' +
    '• ⚠️ Low Stock Alerts\n' +
    '• 📧 Email Notifications (Optional)\n\n' +
    '📋 Sheets:\n' +
    '📋 Master_Products — Add products here\n' +
    '🏢 HO_Stock — Head Office inventory\n' +
    '• Branch_North — Branch_North Branch\n' +
    '• Branch_South — Branch_South Branch\n' +
    '📥 Order_Request — Branch requisitions\n' +
    '• Transfer_Log — Transfer History\n' +
    '• Transaction_Log — Service Use Log\n' +
    '• Dashboard — Summary Dashboard\n\n' +
    '🔧 Developed for Portfolio Demonstration',
    ui.ButtonSet.OK
  );
}


/**
 * Include helper — for including HTML files.
 * Used with HtmlService.createTemplateFromFile().
 * 
 * @param {string} filename - File name to include
 * @returns {string} File content
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}
