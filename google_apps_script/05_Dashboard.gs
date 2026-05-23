/**
 * ============================================================
 * 05_Dashboard.gs — Dashboard Auto-Population
 * ============================================================
 * Populates the Dashboard sheet with data from all sheets.
 * 
 * Dashboard Layout:
 *   Row 1: Headers (Product Name, HO, Branch North, Branch South, Total, Status)
 *   Row 2-13: Product-wise stock summary
 *   Row 15: Blank divider
 *   Row 16+: Summary section (Pending orders, Low stock, Recent transfers)
 * ============================================================
 */

/**
 * 📊 Refreshes the Dashboard — updates all data.
 * Called from Custom Menu → "📊 Refresh Dashboard".
 * Also auto-called via time-driven trigger (every hour).
 */
function refreshDashboard() {
  var dashSheet = getSheet(CONFIG.SHEETS.DASHBOARD);

  // ─── Step 1: Collect Product Stock Data ───
  var stockData = getDashboardStockData_();

  // ─── Step 2: Clear existing data (clear both content and formatting) ───
  var lastRow = Math.max(dashSheet.getLastRow(), 20); // clear at least 20 rows
  var maxCols = Math.max(dashSheet.getMaxColumns(), 15);
  dashSheet.getRange(2, 1, lastRow, maxCols).clear();

  // ─── Step 3: Set headers (in case they're missing) ───
  var headers = ['Product Name', 'HO', 'Branch North', 'Branch South', 'Total', 'Status'];
  dashSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  dashSheet.getRange(1, 1, 1, headers.length)
    .setFontWeight('bold')
    .setBackground('#4F46E5')
    .setFontColor('#FFFFFF');

  // ─── Step 4: Write product data ───
  if (stockData.length > 0) {
    var outputData = [];
    for (var i = 0; i < stockData.length; i++) {
      var item = stockData[i];
      var total = item.hoStock + item.northStock + item.southStock;
      var status = getStockStatusText_(total, item.reorderLevel);

      outputData.push([
        item.productName,
        item.hoStock,
        item.northStock,
        item.southStock,
        total,
        status
      ]);
    }
    dashSheet.getRange(2, 1, outputData.length, 6).setValues(outputData);
  }

  // ─── Step 5: Summary Section (Moved to Right Side, Column H) ───
  writeDashboardSummary_(dashSheet, 2, 8); // Start at Row 2, Col 8 (H)

  // ─── Step 6: Formatting ───
  formatDashboard_(dashSheet, stockData.length);

  showToast('📊 Dashboard updated!', '📊 Dashboard');
}


/**
 * Time-driven trigger handler (wrapper)
 */
function autoRefreshDashboard() {
  try {
    refreshDashboard();
  } catch (e) {
    Logger.log('Auto Dashboard Refresh failed: ' + e.message);
  }
}


// ═════════════════════════════════════════════
// 🔧 DATA COLLECTION
// ═════════════════════════════════════════════

/**
 * Collects product-wise stock data from all sheets.
 * @returns {Object[]} Array of stock data per product
 * @private
 */
function getDashboardStockData_() {
  var masterSheet = getSheet(CONFIG.SHEETS.MASTER_PRODUCTS);
  var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
  var northSheet = getSheet(CONFIG.SHEETS.BRANCH_NORTH);
  var southSheet = getSheet(CONFIG.SHEETS.BRANCH_SOUTH);

  var masterLastRow = masterSheet.getLastRow();
  if (masterLastRow <= 1) return [];

  var masterData = masterSheet.getRange(2, 1, masterLastRow - 1, 6).getValues();

  // Build stock maps for fast lookup
  var hoStockMap = buildStockMap_(hoSheet, CONFIG.COLS.HO.CURRENT_STOCK);
  var northStockMap = buildStockMap_(northSheet, CONFIG.COLS.BRANCH.CURRENT_STOCK);
  var southStockMap = buildStockMap_(southSheet, CONFIG.COLS.BRANCH.CURRENT_STOCK);

  var result = [];
  for (var i = 0; i < masterData.length; i++) {
    var productId = masterData[i][0];
    if (!productId) continue;

    result.push({
      productId: productId,
      productName: masterData[i][1],
      category: masterData[i][2],
      reorderLevel: Number(masterData[i][5]) || 0,
      hoStock: Number(hoStockMap[productId]) || 0,
      northStock: Number(northStockMap[productId]) || 0,
      southStock: Number(southStockMap[productId]) || 0
    });
  }

  return result;
}


/**
 * Converts sheet stock data into a {ProductID: Stock} map.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} stockCol - Stock column index
 * @returns {Object} {productId: stockValue}
 * @private
 */
function buildStockMap_(sheet, stockCol) {
  var map = {};
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return map;

  var idData = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  var stockData = sheet.getRange(2, stockCol, lastRow - 1, 1).getValues();

  for (var i = 0; i < idData.length; i++) {
    if (idData[i][0]) {
      map[idData[i][0]] = stockData[i][0];
    }
  }
  return map;
}


/**
 * Creates status text based on total stock and reorder level.
 * @param {number} total
 * @param {number} reorderLevel
 * @returns {string} Status text with emoji
 * @private
 */
function getStockStatusText_(total, reorderLevel) {
  if (total <= 0) {
    return '🔴 Out of Stock';
  } else if (total <= reorderLevel) {
    return '⚠️ Low Stock';
  } else {
    return '✅ OK';
  }
}


// ═════════════════════════════════════════════
// 📋 SUMMARY SECTION
// ═════════════════════════════════════════════

/**
 * Writes the summary section on the Dashboard on the right side.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} startRow
 * @param {number} startCol
 * @private
 */
function writeDashboardSummary_(sheet, startRow, startCol) {
  // ─── Summary Header ───
  sheet.getRange(startRow, startCol).setValue('📋 Summary');
  sheet.getRange(startRow, startCol, 1, 6)
    .merge()
    .setFontWeight('bold')
    .setFontSize(12)
    .setBackground('#1F2937')
    .setFontColor('#FFFFFF');

  var row = startRow + 1;

  // ─── Pending Orders Count ───
  var pendingCount = getPendingOrderCount_();
  sheet.getRange(row, startCol).setValue('📝 Pending Orders:');
  sheet.getRange(row, startCol).setFontWeight('bold');
  sheet.getRange(row, startCol + 1).setValue(pendingCount).setNumberFormat('0');
  sheet.getRange(row, startCol + 1).setFontWeight('bold');
  if (pendingCount > 0) {
    sheet.getRange(row, startCol + 1).setFontColor('#D97706'); // Warning color
  }
  row++;

  // ─── Low Stock Products ───
  var lowStockProducts = getLowStockProductNames_();
  sheet.getRange(row, startCol).setValue('⚠️ Low Stock Products:');
  sheet.getRange(row, startCol).setFontWeight('bold');
  sheet.getRange(row, startCol + 1).setValue(lowStockProducts.length > 0 ? lowStockProducts.join(', ') : 'None');
  sheet.getRange(row, startCol + 1, 1, 5).merge();
  if (lowStockProducts.length > 0) {
    sheet.getRange(row, startCol + 1).setFontColor('#DC2626');
  }
  row++;

  // ─── Total Products ───
  var masterSheet = getSheet(CONFIG.SHEETS.MASTER_PRODUCTS);
  sheet.getRange(row, startCol).setValue('📦 Total Products:');
  sheet.getRange(row, startCol).setFontWeight('bold');
  sheet.getRange(row, startCol + 1).setValue(masterSheet.getLastRow() - 1).setNumberFormat('0');
  row++;

  // ─── Last Updated ───
  sheet.getRange(row, startCol).setValue('🕐 Last Updated:');
  sheet.getRange(row, startCol).setFontWeight('bold');
  sheet.getRange(row, startCol + 1).setValue(formatDate(new Date()) + ' ' + 
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm:ss'));
  sheet.getRange(row, startCol + 1, 1, 3).merge();
  row++;

  // ─── Recent Transfers (last 5) ───
  row++;
  sheet.getRange(row, startCol).setValue('📦 Recent Transfers');
  sheet.getRange(row, startCol, 1, 6)
    .merge()
    .setFontWeight('bold')
    .setFontSize(11)
    .setBackground('#374151')
    .setFontColor('#FFFFFF');
  row++;

  // Transfer headers
  var transferHeaders = ['Date', 'Product', 'From', 'To', 'Qty', 'By'];
  sheet.getRange(row, startCol, 1, 6).setValues([transferHeaders]);
  sheet.getRange(row, startCol, 1, 6).setFontWeight('bold').setBackground('#E5E7EB');
  row++;

  // Last 5 transfers
  var transfers = getRecentTransfers_(5);
  if (transfers.length > 0) {
    sheet.getRange(row, startCol, transfers.length, 6).setValues(transfers);
  } else {
    sheet.getRange(row, startCol).setValue('No transfers yet');
    sheet.getRange(row, startCol, 1, 6).merge().setFontColor('#6B7280');
  }
}


/**
 * Gets the count of pending orders.
 * @returns {number}
 * @private
 */
function getPendingOrderCount_() {
  var sheet = getSheet(CONFIG.SHEETS.ORDER_REQUEST);
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 0;

  var statuses = sheet.getRange(2, CONFIG.COLS.ORDER.STATUS, lastRow - 1, 1).getValues();
  var count = 0;
  for (var i = 0; i < statuses.length; i++) {
    if (statuses[i][0] === CONFIG.STATUS.PENDING) count++;
  }
  return count;
}


/**
 * Gets names of low stock products.
 * @returns {string[]}
 * @private
 */
function getLowStockProductNames_() {
  var hoSheet = getSheet(CONFIG.SHEETS.HO_STOCK);
  var lastRow = hoSheet.getLastRow();
  if (lastRow <= 1) return [];

  var data = hoSheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var lowStock = [];

  for (var i = 0; i < data.length; i++) {
    var currentStock = Number(data[i][4]); // Column E (index 4)
    var reorderLevel = Number(data[i][5]); // Column F (index 5)

    if (currentStock <= reorderLevel && data[i][0]) {
      lowStock.push(data[i][1]); // Product Name
    }
  }
  return lowStock;
}


/**
 * Gets the most recent N transfers.
 * @param {number} count - How many to retrieve
 * @returns {Array[]} 2D array of transfer data
 * @private
 */
function getRecentTransfers_(count) {
  var sheet = getSheet(CONFIG.SHEETS.TRANSFER_LOG);
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  var startRow = Math.max(2, lastRow - count + 1);
  var numRows = lastRow - startRow + 1;

  var data = sheet.getRange(startRow, 1, numRows, 7).getValues();

  // Reverse order (newest first)
  var result = [];
  for (var i = data.length - 1; i >= 0; i--) {
    result.push([
      data[i][0], // Date
      data[i][2], // Product Name
      data[i][3], // From
      data[i][4], // To
      data[i][5], // Qty
      data[i][6]  // Approved By
    ]);
  }
  return result;
}


// ═════════════════════════════════════════════
// 🎨 DASHBOARD FORMATTING
// ═════════════════════════════════════════════

/**
 * Applies visual formatting to the Dashboard.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {number} productCount
 * @private
 */
function formatDashboard_(sheet, productCount) {
  if (productCount <= 0) return;

  var dataRange = sheet.getRange(2, 1, productCount, 6);

  // Alternating row colors
  for (var i = 0; i < productCount; i++) {
    var rowRange = sheet.getRange(i + 2, 1, 1, 6);
    if (i % 2 === 0) {
      rowRange.setBackground('#F9FAFB');
    } else {
      rowRange.setBackground('#FFFFFF');
    }
  }

  // Status column conditional coloring
  for (var i = 0; i < productCount; i++) {
    var statusCell = sheet.getRange(i + 2, 6);
    var statusValue = statusCell.getValue();

    if (statusValue.indexOf('Out') !== -1) {
      statusCell.setBackground('#FEE2E2').setFontColor('#DC2626').setFontWeight('bold');
    } else if (statusValue.indexOf('Low') !== -1) {
      statusCell.setBackground('#FEF3C7').setFontColor('#D97706').setFontWeight('bold');
    } else {
      statusCell.setBackground('#D1FAE5').setFontColor('#059669').setFontWeight('bold');
    }
  }

  // Number columns center align
  sheet.getRange(2, 2, productCount, 4).setHorizontalAlignment('center');

  // Auto-resize columns
  for (var col = 1; col <= 6; col++) {
    sheet.autoResizeColumn(col);
  }

  // Add border to data table
  sheet.getRange(1, 1, productCount + 1, 6)
    .setBorder(true, true, true, true, true, true, '#D1D5DB', SpreadsheetApp.BorderStyle.SOLID);
}
