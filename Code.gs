// ============================================================================
// SariPOS - Google Apps Script (Code.gs) - v14 (Updated with LockService)
// Features:
//   - Concurrency protection via LockService.getScriptLock() in doPost()
//   - Row-level sync (product_upsert, product_delete, sale_upsert, sale_delete)
//   - Multi-category preservation in Inventory "Category" column
//   - Preserves "Paid Via Event" in CreditsHistory (Col K)
//   - Full Push / Pull (full_sync & doGet?mode=full)
//   - SyncLog with "Vendor / Device" and "Device ID" columns
//   - Delta Sync (doGet?since=...&deviceId=...) that skips self-originated events
//   - Spreadsheet formula injection sanitization (sanitizeCell)
//   - Compatible with CORS POST (Content-Type: text/plain;charset=utf-8)
// ============================================================================

const INV_HEADERS = [
  'ID', 'SKU', 'Name', 'Category', 'Cost', 'Price', 'Stock / Balance',
  'Low-Stock Threshold', 'Pricing Type', 'Unit', 'Bundle Qty', 'Networks', 'Fee Tiers (JSON)', 'Alias'
];

const TX_HEADERS = [
  'Ref ID', 'Timestamp', 'Payment Method', 'Subtotal', 'Discount',
  'Total', 'Profit', 'Tendered', 'Change', 'Items', 'Items (JSON)'
];

const CR_HEADERS = [
  'Customer Name', 'Ref ID', 'Timestamp', 'Type', 'Status',
  'Paid At', 'Amount', 'Profit', 'Items', 'Items (JSON)', 'Paid Via Event'
];

const SYNCLOG_HEADERS = [
  'Sync At', 'Vendor / Device', 'Device ID', 'Table', 'Action', 'Record ID', 'Changes (JSON)'
];

// Helper: Prevent spreadsheet formula injection (=, +, -, @, tab, CR)
function sanitizeCell(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  const s = String(val);
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

// Helper: Retrieve an existing sheet or create it with headers (and auto-sync Row 1 headers)
function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
  } else if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  } else {
    const currentHeaders = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
    const needsUpdate = headers.some((h, i) => String(currentHeaders[i] ?? '').trim() !== h);
    if (needsUpdate) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    }
  }
  return sheet;
}

// Helper: Append a structured event row to SyncLog
function logSyncEvent(ss, vendorDevice, deviceId, table, action, recordId, payloadObj) {
  const logSheet = getOrCreateSheet(ss, 'SyncLog', SYNCLOG_HEADERS);
  logSheet.appendRow([
    new Date().toISOString(),
    sanitizeCell(vendorDevice || 'Unknown Device'),
    sanitizeCell(deviceId || ''),
    sanitizeCell(table),
    sanitizeCell(action),
    sanitizeCell(recordId || ''),
    payloadObj ? JSON.stringify(payloadObj) : ''
  ]);
}

// Helper: Find a 1-based row number by matching an ID in idColIndex (1-based)
function findRowById(sheet, idColIndex, targetId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return -1;
  const values = sheet.getRange(2, idColIndex, lastRow - 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]) === String(targetId)) {
      return i + 2;
    }
  }
  return -1;
}

// Converters: App objects -> Spreadsheet rows
function productToRow(p) {
  const catStr = Array.isArray(p.categories) && p.categories.length > 0
    ? p.categories.map(c => String(c || '').trim()).filter(Boolean).join(', ')
    : (p.category || 'General');
  return [
    sanitizeCell(p.id || ''),
    sanitizeCell(p.sku || ''),
    sanitizeCell(p.name || ''),
    sanitizeCell(catStr),
    p.cost ?? 0,
    p.price ?? 0,
    p.stock ?? 0,
    p.threshold ?? 0,
    sanitizeCell(p.pricingType || 'unit'),
    sanitizeCell(p.unit || (p.pricingType === 'load' ? 'PHP' : 'pcs')),
    p.bundleQty ?? 1,
    sanitizeCell(Array.isArray(p.loadNetworks) ? p.loadNetworks.join(' + ') : ''),
    Array.isArray(p.loadTiers) ? JSON.stringify(p.loadTiers) : '',
    sanitizeCell(p.alias || '')
  ];
}

function txToRow(s) {
  const itemsArr = Array.isArray(s.items) ? s.items : [];
  return [
    sanitizeCell(s.id || ''),
    s.timestamp || '',
    sanitizeCell(s.paymentMethod || ''),
    s.subtotal ?? 0,
    s.discount ?? 0,
    s.total ?? 0,
    s.profit ?? 0,
    s.tendered ?? 0,
    s.change ?? 0,
    sanitizeCell(itemsArr.map(i => `${i.name} (${i.qty} ${i.unit || 'pcs'})`).join('; ')),
    JSON.stringify(itemsArr)
  ];
}

function creditToRow(s) {
  const isPay = s.type === 'credit_payment' || s.paymentMethod === 'Credit Payment';
  const itemsArr = isPay ? [] : (Array.isArray(s.items) ? s.items : []);
  return [
    sanitizeCell(s.customerName || 'Unknown Customer'),
    sanitizeCell(s.id || ''),
    s.timestamp || '',
    isPay ? 'Payment' : 'Credit',
    isPay ? 'Received' : (s.isPaid ? 'Paid' : 'Unpaid'),
    s.paidAt || '',
    isPay ? (s.total ?? 0) : -(s.total ?? 0),
    s.profit ?? 0,
    sanitizeCell(isPay ? '' : itemsArr.map(i => `${i.name} (${i.qty} ${i.unit || 'pcs'})`).join('; ')),
    isPay ? '[]' : JSON.stringify(itemsArr),
    isPay ? '' : (s.paidViaEvent ? 'TRUE' : '')
  ];
}

// Row CRUD helpers
function upsertRow(sheet, idColIndex, targetId, rowData) {
  const rowIdx = findRowById(sheet, idColIndex, targetId);
  if (rowIdx > 0) {
    sheet.getRange(rowIdx, 1, 1, rowData.length).setValues([rowData]);
  } else {
    sheet.appendRow(rowData);
  }
}

function deleteRowById(sheet, idColIndex, targetId) {
  const rowIdx = findRowById(sheet, idColIndex, targetId);
  if (rowIdx > 0) {
    sheet.deleteRow(rowIdx);
  }
}

// JSON response helper
function ok(payload) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', ...payload }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Helper: Verify shared secret token from Script Properties
function isAuthorized(providedToken) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_SECRET') || '';
  // Reject all requests if API_SECRET is not set yet or doesn't match
  if (!expected) return false;
  return String(providedToken || '').trim() === String(expected).trim();
}

function unauthorized() {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'error', message: 'Unauthorized: invalid or missing sync token' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// ============================================================================
// HTTP POST: Receive row-level events or full_sync overwrite from SariPOS
// ============================================================================
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    // Acquire script lock to prevent race conditions when multiple devices sync simultaneously
    lock.waitLock(10000);

    const data = JSON.parse(e.postData.contents);
    if (!isAuthorized(data.token)) return unauthorized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = data.action || 'full_sync';
    const vendorDevice = data.vendorDevice || 'Unknown Device';
    const deviceId = data.deviceId || '';

    // 1. Targeted Inventory Upsert
    if (action === 'product_upsert' && data.product) {
      const invSheet = getOrCreateSheet(ss, 'Inventory', INV_HEADERS);
      upsertRow(invSheet, 1, data.product.id, productToRow(data.product));
      logSyncEvent(ss, vendorDevice, deviceId, 'Inventory', 'product_upsert', data.product.id, data.product);
      return ok({ action, id: data.product.id });
    }

    // 1b. Sync Custom Categories
    if (action === 'categories_sync' && Array.isArray(data.customCategories)) {
      PropertiesService.getScriptProperties().setProperty('CUSTOM_CATEGORIES', JSON.stringify(data.customCategories));
      logSyncEvent(ss, vendorDevice, deviceId, 'Settings', 'categories_sync', 'categories', { customCategories: data.customCategories });
      return ok({ action });
    }

    // 2. Targeted Inventory Delete
    if (action === 'product_delete' && data.id) {
      const invSheet = getOrCreateSheet(ss, 'Inventory', INV_HEADERS);
      deleteRowById(invSheet, 1, data.id);
      logSyncEvent(ss, vendorDevice, deviceId, 'Inventory', 'product_delete', data.id, null);
      return ok({ action, id: data.id });
    }

    // 3. Targeted Sale / Credit Upsert
    if (action === 'sale_upsert' && data.sale) {
      const s = data.sale;
      const isCredit = s.paymentMethod === 'Credit (utang)' || s.paymentMethod === 'Store Credit';
      const isPay = s.type === 'credit_payment' || s.paymentMethod === 'Credit Payment';
      if (isCredit || isPay) {
        const crSheet = getOrCreateSheet(ss, 'CreditsHistory', CR_HEADERS);
        upsertRow(crSheet, 2, s.id, creditToRow(s)); // Col 2 = Ref ID
        logSyncEvent(ss, vendorDevice, deviceId, 'CreditsHistory', 'sale_upsert', s.id, s);
      } else {
        const txSheet = getOrCreateSheet(ss, 'TransactionLog', TX_HEADERS);
        upsertRow(txSheet, 1, s.id, txToRow(s)); // Col 1 = Ref ID
        logSyncEvent(ss, vendorDevice, deviceId, 'TransactionLog', 'sale_upsert', s.id, s);
      }
      return ok({ action, id: s.id });
    }

    // 4. Targeted Sale / Credit Delete
    if (action === 'sale_delete' && data.id) {
      if (data.isCredit) {
        deleteRowById(getOrCreateSheet(ss, 'CreditsHistory', CR_HEADERS), 2, data.id);
        logSyncEvent(ss, vendorDevice, deviceId, 'CreditsHistory', 'sale_delete', data.id, null);
      } else {
        deleteRowById(getOrCreateSheet(ss, 'TransactionLog', TX_HEADERS), 1, data.id);
        logSyncEvent(ss, vendorDevice, deviceId, 'TransactionLog', 'sale_delete', data.id, null);
      }
      return ok({ action, id: data.id });
    }

    // 5. Full Push Overwrite (from "Force Sync -> Push" or initial sync)
    const invSheet = getOrCreateSheet(ss, 'Inventory', INV_HEADERS);
    invSheet.clearContents();
    invSheet.appendRow(INV_HEADERS);
    const products = Array.isArray(data.products) ? data.products : [];
    if (products.length > 0) {
      const invRows = products.map(productToRow);
      invSheet.getRange(2, 1, invRows.length, invRows[0].length).setValues(invRows);
    }

    let txLog = [];
    let crHist = [];
    if (data.sales && typeof data.sales === 'object' && !Array.isArray(data.sales)) {
      txLog = Array.isArray(data.sales.transactionLog) ? data.sales.transactionLog : [];
      crHist = Array.isArray(data.sales.creditsHistory) ? data.sales.creditsHistory : [];
    } else if (Array.isArray(data.sales)) {
      data.sales.forEach(s => {
        const isCredit = s.paymentMethod === 'Credit (utang)' || s.paymentMethod === 'Store Credit';
        const isPay = s.type === 'credit_payment' || s.paymentMethod === 'Credit Payment';
        if (isCredit || isPay) crHist.push(s);
        else txLog.push(s);
      });
    }

    const txSheet = getOrCreateSheet(ss, 'TransactionLog', TX_HEADERS);
    txSheet.clearContents();
    txSheet.appendRow(TX_HEADERS);
    if (txLog.length > 0) {
      const txRows = txLog.map(txToRow);
      txSheet.getRange(2, 1, txRows.length, txRows[0].length).setValues(txRows);
    }

    const crSheet = getOrCreateSheet(ss, 'CreditsHistory', CR_HEADERS);
    crSheet.clearContents();
    crSheet.appendRow(CR_HEADERS);
    if (crHist.length > 0) {
      const crRows = crHist.map(creditToRow);
      crSheet.getRange(2, 1, crRows.length, crRows[0].length).setValues(crRows);
    }

    logSyncEvent(ss, vendorDevice, deviceId, 'ALL', 'full_sync', '', {
      products: products.length,
      transactions: txLog.length,
      credits: crHist.length
    });

    if (Array.isArray(data.customCategories)) {
      PropertiesService.getScriptProperties().setProperty('CUSTOM_CATEGORIES', JSON.stringify(data.customCategories));
    }

    return ok({ action: 'full_sync', version: 5 });
  } catch (err) {
    console.error('doPost error:', err);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    // Always release the lock so subsequent requests don't time out
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

// ============================================================================
// HTTP GET: Full Pull (?mode=full) or Delta Sync (?since=...&deviceId=...)
// ============================================================================
function doGet(e) {
  try {
    const reqToken = (e && e.parameter && e.parameter.token) || '';
    if (!isAuthorized(reqToken)) return unauthorized();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const serverTime = new Date().toISOString();
    const mode = (e && e.parameter && e.parameter.mode) || 'delta';

    // Mode 1: Full Pull (overwrites local device data)
    if (mode === 'full') {
      const invRows = getOrCreateSheet(ss, 'Inventory', INV_HEADERS).getDataRange().getValues();
      const products = invRows.slice(1).map(r => {
        let loadTiers = [];
        try { loadTiers = r[12] ? JSON.parse(r[12]) : []; } catch (err) {}
        const cats = String(r[3] || 'General').split(',').map(s => s.trim()).filter(Boolean);
        const finalCats = cats.length > 0 ? cats : ['General'];
        return {
          id: r[0],
          sku: String(r[1] ?? ''),
          name: r[2],
          categories: finalCats,
          category: finalCats[0],
          cost: Number(r[4]) || 0,
          price: Number(r[5]) || 0,
          stock: Number(r[6]) || 0,
          threshold: Number(r[7]) || 0,
          pricingType: r[8] || 'unit',
          unit: r[9] || 'pcs',
          bundleQty: Number(r[10]) || 1,
          loadNetworks: r[11] ? String(r[11]).split(' + ') : [],
          loadTiers,
          alias: String(r[13] ?? '').trim()
        };
      });

      const txRows = getOrCreateSheet(ss, 'TransactionLog', TX_HEADERS).getDataRange().getValues();
      const transactionLog = txRows.slice(1).map(r => {
        let items = [];
        try { items = r[10] ? JSON.parse(r[10]) : []; } catch (err) { items = []; }
        return {
          id: r[0],
          timestamp: r[1],
          paymentMethod: r[2],
          subtotal: Number(r[3]) || 0,
          discount: Number(r[4]) || 0,
          total: Number(r[5]) || 0,
          profit: Number(r[6]) || 0,
          tendered: Number(r[7]) || 0,
          change: Number(r[8]) || 0,
          items,
          isPaid: true
        };
      });

      const crRows = getOrCreateSheet(ss, 'CreditsHistory', CR_HEADERS).getDataRange().getValues();
      const creditsHistory = crRows.slice(1).map(r => {
        const isPay = r[3] === 'Payment';
        let items = [];
        if (!isPay) {
          try { items = r[9] ? JSON.parse(r[9]) : []; } catch (err) { items = []; }
        }
        const paidViaEvent = !isPay && (r[10] === true || String(r[10] || '').toUpperCase() === 'TRUE');
        return {
          customerName: r[0],
          id: r[1],
          timestamp: r[2],
          type: isPay ? 'credit_payment' : undefined,
          paymentMethod: isPay ? 'Credit Payment' : 'Credit (utang)',
          isPaid: isPay ? true : r[4] === 'Paid',
          paidAt: r[5] || '',
          paidViaEvent: paidViaEvent || undefined,
          total: Math.abs(Number(r[6]) || 0),
          profit: Number(r[7]) || 0,
          items
        };
      });

      let customCategories = [];
      try {
        const savedCats = PropertiesService.getScriptProperties().getProperty('CUSTOM_CATEGORIES');
        if (savedCats) customCategories = JSON.parse(savedCats);
      } catch (err) { customCategories = []; }

      return ok({ serverTime, products, transactionLog, creditsHistory, customCategories });
    }

    // Mode 2: Delta Sync (pulls SyncLog events since lastSync, ignoring self)
    const sinceStr = (e && e.parameter && e.parameter.since) || '';
    const reqDeviceId = (e && e.parameter && e.parameter.deviceId) || '';
    const sinceMs = sinceStr ? new Date(sinceStr).getTime() : 0;
    const logRows = getOrCreateSheet(ss, 'SyncLog', SYNCLOG_HEADERS).getDataRange().getValues();
    const events = [];

    for (let i = 1; i < logRows.length; i++) {
      const [syncAt, vendorDevice, deviceId, table, action, recordId, changesJson] = logRows[i];
      if (action === 'full_sync') continue;
      // Ignore events pushed by the requesting device itself
      if (reqDeviceId && deviceId && String(deviceId) === String(reqDeviceId)) continue;

      const rowMs = new Date(syncAt).getTime();
      if (!isNaN(rowMs) && rowMs > sinceMs) {
        let payload = null;
        try { payload = changesJson ? JSON.parse(changesJson) : null; } catch (err) {}
        events.push({ syncAt, vendorDevice, deviceId, table, action, recordId, payload });
      }
    }

    return ok({ serverTime, events });
  } catch (err) {
    console.error('doGet error:', err);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}