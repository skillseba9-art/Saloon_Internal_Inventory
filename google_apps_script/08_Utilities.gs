/**
 * ============================================================
 * 08_Utilities.gs — Configuration & Helper Functions
 * ============================================================
 * Shared constants and utility functions used across all modules.
 * This file loads first (alphabetically last, but Google Apps
 * Script loads all .gs files together).
 * ============================================================
 */

// ─────────────────────────────────────────────
// 📌 CONFIGURATION — Sheet Names
// ─────────────────────────────────────────────
var CONFIG = {
  SHEETS: {
    MASTER_PRODUCTS: 'Master_Products',
    HO_STOCK: 'HO_Stock',
    BRANCH_NORTH: 'Branch_North',
    BRANCH_SOUTH: 'Branch_South',
    ORDER_REQUEST: 'Order_Request',
    TRANSFER_LOG: 'Transfer_Log',
    TRANSACTION_LOG: 'Transaction_Log',
    DASHBOARD: 'Dashboard'
  },

  // ─────────────────────────────────────────────
  // 📌 Branch Name ↔ Sheet Mapping
  // ─────────────────────────────────────────────
  BRANCH_MAP: {
    'Branch_North': 'Branch_North',
    'Branch_South': 'Branch_South'
  },

  // Reverse mapping: Sheet name → Display name
  BRANCH_DISPLAY: {
    'Branch_North': 'Branch_North',
    'Branch_South': 'Branch_South'
  },

  // ─────────────────────────────────────────────
  // 📌 Column Indices (1-based)
  // ─────────────────────────────────────────────
  COLS: {
    // Master_Products columns
    MASTER: {
      PRODUCT_ID: 1,    // A
      PRODUCT_NAME: 2,  // B
      CATEGORY: 3,      // C
      UNIT: 4,          // D
      UNIT_COST: 5,     // E
      REORDER_LEVEL: 6  // F
    },

    // HO_Stock columns
    HO: {
      PRODUCT_ID: 1,       // A
      PRODUCT_NAME: 2,     // B
      OPENING_STOCK: 3,    // C
      RECEIVED_PENDING: 4, // D
      CURRENT_STOCK: 5,    // E
      REORDER_LEVEL: 6,    // F
      ALERT: 7             // G
    },

    // Branch (North & South) columns
    BRANCH: {
      PRODUCT_ID: 1,      // A
      PRODUCT_NAME: 2,    // B
      OPENING_STOCK: 3,   // C
      CURRENT_STOCK: 4    // D
    },

    // Order_Request columns
    ORDER: {
      DATE: 1,            // A
      REQUEST_ID: 2,      // B
      FROM_BRANCH: 3,     // C
      PRODUCT_ID: 4,      // D
      PRODUCT_NAME: 5,    // E
      QUANTITY: 6,        // F
      STATUS: 7,          // G
      HO_REMARKS: 8       // H
    },

    // Transfer_Log columns
    TRANSFER: {
      TRANSFER_DATE: 1,   // A
      PRODUCT_ID: 2,      // B
      PRODUCT_NAME: 3,    // C
      FROM_BRANCH: 4,     // D
      TO_BRANCH: 5,       // E
      QUANTITY: 6,        // F
      APPROVED_BY: 7      // G
    },

    // Transaction_Log columns
    TRANSACTION: {
      DATE: 1,              // A
      PRODUCT_ID: 2,        // B
      PRODUCT_NAME: 3,      // C
      BRANCH: 4,            // D
      TRANSACTION_TYPE: 5,  // E
      QUANTITY: 6,          // F
      STAFF_NAME: 7         // G
    },

    // Dashboard columns
    DASHBOARD: {
      PRODUCT_NAME: 1,  // A
      HO: 2,            // B
      BRANCH_NORTH: 3,  // C
      BRANCH_SOUTH: 4,  // D
      TOTAL: 5,          // E
      STATUS: 6          // F
    }
  },

  // ─────────────────────────────────────────────
  // 📌 Status Values
  // ─────────────────────────────────────────────
  STATUS: {
    PENDING: 'Pending',
    APPROVED: 'Approved',
    REJECTED: 'Rejected',
    DELIVERED: 'Delivered'
  },

  // ─────────────────────────────────────────────
  // 📌 HO Remarks Values
  // ─────────────────────────────────────────────
  REMARKS: {
    WAITING: 'Waiting approval',
    READY: 'Ready to send',
    SENT: 'Stock sent',
    REJECTED: 'Order rejected',
    INSUFFICIENT: 'Insufficient HO stock'
  },

  // ─────────────────────────────────────────────
  // 📌 Transaction Types
  // ─────────────────────────────────────────────
  TRANSACTION_TYPES: ['Service Use', 'Damage', 'Return', 'Adjustment'],

  // ─────────────────────────────────────────────
  // 📌 Email Settings (optional — update with real emails)
  // ─────────────────────────────────────────────
  EMAIL: {
    HO_EMAIL: '',        // HO admin email — set during setup
    SEND_ALERTS: false   // Set to true to enable email alerts
  }
};


// ═════════════════════════════════════════════
// 🔧 HELPER FUNCTIONS
// ═════════════════════════════════════════════

/**
 * Gets a specific sheet from the spreadsheet.
 * @param {string} sheetName - Name of the sheet
 * @returns {GoogleAppsScript.Spreadsheet.Sheet} Sheet object
 * @throws {Error} Throws error if sheet is not found
 */
function getSheet(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error('Sheet "' + sheetName + '" not found! Please check the sheet name.');
  }
  return sheet;
}


/**
 * Finds the row number for a specific Product ID in a sheet.
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet - Target sheet
 * @param {string} productId - e.g., "PRD-001"
 * @param {number} [colIndex=1] - Product ID column (default = 1 = A)
 * @returns {number} Row number (1-based), returns -1 if not found
 */
function findRowByProductId(sheet, productId, colIndex) {
  colIndex = colIndex || 1;
  var data = sheet.getRange(2, colIndex, sheet.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < data.length; i++) {
    if (data[i][0] === productId) {
      return i + 2; // +2 because row 1 = header, array is 0-based
    }
  }
  return -1;
}


/**
 * Converts a date to "DD-MMM-YYYY" format.
 * @param {Date} date - JavaScript Date object
 * @returns {string} Formatted date, e.g., "18-May-2026"
 */
function formatDate(date) {
  var months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
                'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  var day = date.getDate();
  var month = months[date.getMonth()];
  var year = date.getFullYear();
  // Keep day in 2-digit format
  if (day < 10) day = '0' + day;
  return day + '-' + month + '-' + year;
}


/**
 * Generates an auto-increment Request ID.
 * Creates the next ID from the last existing ID.
 * @returns {string} New Request ID, e.g., "REQ-007"
 */
function generateRequestId() {
  var sheet = getSheet(CONFIG.SHEETS.ORDER_REQUEST);
  var lastRow = sheet.getLastRow();

  if (lastRow <= 1) {
    return 'REQ-001';
  }

  // Read last Request ID
  var lastId = sheet.getRange(lastRow, CONFIG.COLS.ORDER.REQUEST_ID).getValue();
  var numPart = parseInt(lastId.toString().replace('REQ-', ''), 10);
  var nextNum = numPart + 1;

  // 3-digit padding (001, 002, ... 010, ... 100)
  var padded = ('000' + nextNum).slice(-3);
  return 'REQ-' + padded;
}


/**
 * Looks up Product Name from Product ID.
 * @param {string} productId - e.g., "PRD-001"
 * @returns {string} Product name, returns empty string if not found
 */
function getProductNameById(productId) {
  var sheet = getSheet(CONFIG.SHEETS.MASTER_PRODUCTS);
  var row = findRowByProductId(sheet, productId, CONFIG.COLS.MASTER.PRODUCT_ID);
  if (row === -1) return '';
  return sheet.getRange(row, CONFIG.COLS.MASTER.PRODUCT_NAME).getValue();
}


/**
 * Returns the sheet name for a given branch display name.
 * @param {string} branchName - "Branch_North" or "Branch_South"
 * @returns {string} Sheet name, e.g., "Branch_North"
 */
function getBranchSheetName(branchName) {
  var sheetName = CONFIG.BRANCH_MAP[branchName];
  if (!sheetName) {
    throw new Error('Unknown branch: "' + branchName + '". Must be Branch_North or Branch_South.');
  }
  return sheetName;
}


/**
 * Gets the current user's email address.
 * @returns {string} User email, or "Admin" if not available
 */
function getCurrentUserEmail() {
  try {
    return Session.getActiveUser().getEmail() || 'Admin';
  } catch (e) {
    return 'Admin';
  }
}


/**
 * Shows a toast notification (small popup at bottom of sheet).
 * @param {string} message - Message to display
 * @param {string} [title='Saloon Inventory'] - Toast title
 * @param {number} [duration=5] - Duration in seconds
 */
function showToast(message, title, duration) {
  title = title || '📦 Saloon Inventory';
  duration = duration || 5;
  SpreadsheetApp.getActiveSpreadsheet().toast(message, title, duration);
}


/**
 * Gets a list of all branch display names from the config.
 * @returns {string[]} Branch display names, e.g., ["Branch_North", "Branch_South"]
 */
function getBranchList() {
  return Object.keys(CONFIG.BRANCH_MAP);
}


/**
 * Gets a list of all products from Master_Products.
 * @returns {Object[]} Array of {id, name, category, unit}
 */
function getProductList() {
  var sheet = getSheet(CONFIG.SHEETS.MASTER_PRODUCTS);
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  var data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  var products = [];
  for (var i = 0; i < data.length; i++) {
    if (data[i][0]) { // Skip if Product ID is empty
      products.push({
        id: data[i][0],
        name: data[i][1],
        category: data[i][2],
        unit: data[i][3]
      });
    }
  }
  return products;
}


/**
 * Gets the current stock of a specific product in a sheet.
 * @param {string} sheetName - Name of the sheet
 * @param {string} productId - Product ID
 * @param {number} stockCol - Stock column index
 * @returns {number} Current stock quantity
 */
function getStockForProduct(sheetName, productId, stockCol) {
  var sheet = getSheet(sheetName);
  var row = findRowByProductId(sheet, productId);
  if (row === -1) return 0;
  return Number(sheet.getRange(row, stockCol).getValue()) || 0;
}
