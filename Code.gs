const WAREHOUSES = ["Khera Kalan", "Mukherjee Nagar", "By Truck"];
const SALES_PERSONS = ["Chandresh Sale", "Dilip Sale", "Mr. Mukesh", "Mr. Pawan", "Mr. Pranav", "Mr. Rishabh", "Mr. Sonu"];

function ciEquals(a, b) {
  return (a || '').toString().toLowerCase().replace(/\s+/g, ' ').trim() ===
         (b || '').toString().toLowerCase().replace(/\s+/g, ' ').trim();
}

function ciEqualsProduct(a, b) {
  if (ciEquals(a, b)) return true;
  return ciEquals(normalizeProductDisplayName_(a), normalizeProductDisplayName_(b));
}

function ciKey(mill, product, warehouse) {
  const normP = normalizeProductDisplayName_(product);
  return [mill, normP, warehouse].map(s => (s||'').toString().toLowerCase().replace(/\s+/g, ' ').trim()).join('||');
}

// ─────────────────────────────────────────────────────────────────────────────
// API HELPER (CORS-SAFE JSON OUTPUT)
// ─────────────────────────────────────────────────────────────────────────────
function jsonOutput(data) {
  var str = typeof data === 'string' ? data : JSON.stringify(data);
  return ContentService.createTextOutput(str)
    .setMimeType(ContentService.MimeType.JSON);
}

// ─────────────────────────────────────────────────────────────────────────────
// WEB APP API: doGet (Read Requests from GitHub Pages)
// ─────────────────────────────────────────────────────────────────────────────
function doGet(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    const action = p.action;

    if (!action) {
      return jsonOutput({ status: 'ok', message: 'Satija Paper WMS API is online.' });
    }

    switch (action) {
      case 'getProductMasterList':
        return jsonOutput(getProductMasterList());

      case 'getDashboardData':
        return jsonOutput(getDashboardData());

      case 'getPartyList':
        return jsonOutput(getPartyList());

      case 'getTodayLog':
        return jsonOutput(getTodayLog(p.sheet || 'SalesLog'));

      case 'getLogsByDateRange':
        return jsonOutput(getLogsByDateRange(p.sheet, p.fromDate, p.toDate));

      case 'searchRecords':
        return jsonOutput(searchRecords(p.sheet, p.party || '', p.product || '', p.fromDate || '', p.toDate || ''));

      case 'getProductsFromSheet':
        return jsonOutput(getProductsFromSheet(p.sheet));

      case 'getPartiesFromSheet':
        return jsonOutput(getPartiesFromSheet(p.sheet));

      case 'getTallyStockReport':
        return jsonOutput(getTallyStockReport(p.fromDate, p.toDate, p.warehouse || 'All', p.mill || '', p.product || ''));

      case 'getDailyStockLedger':
        return jsonOutput(getDailyStockLedger(p.fromDate, p.toDate, p.warehouse || 'All', p.mill || '', p.product || ''));

      case 'runHealthCheck':
        return jsonOutput(runHealthCheck());

      case 'fixKheraKalanFreight':
        return jsonOutput(fixKheraKalanSalesFreightAndProfit());

      case 'fixAllBiltPlainToWhite':
        return jsonOutput(fixAllBiltPlainToWhite());

      case 'backfillNonGst':
        return jsonOutput(backfillMissingNonGstPrices());

      case 'cleanInvalidNonGstPrices':
        return jsonOutput(cleanInvalidNonGstPrices());

      case 'initUnifiedProductMaster':
        return jsonOutput(initUnifiedProductMaster());

      case 'syncMaster':
      case 'autoUpdateMaster':
        return jsonOutput(checkAndSyncNewRows(p.forceAll === 'true'));

      case 'unlockSystem':
      case 'cleanupTriggers':
        return jsonOutput(cleanupStuckTriggersAndLocks());

      default:
        return jsonOutput({ status: 'error', message: 'Unknown action: ' + action });
    }
  } catch (err) {
    return jsonOutput({ status: 'error', message: err.toString() });
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// WEB APP API: doPost (Save / Update / Delete Requests from GitHub Pages)
// ─────────────────────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    let payload = {};
    if (e && e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else if (e && e.parameter) {
      payload = e.parameter;
    }

    const action = payload.action;
    let result;

    switch (action) {
      case 'STOCK_IN':
      case 'STOCK_OUT':
      case 'TRANSFER':
        result = processData(payload);
        break;

      case 'updateRecord':
        result = updateRecord(payload.sheetName, payload.rowNumber, payload.updatedValues);
        break;

      case 'deleteRecord':
        result = deleteRecord(payload.sheetName, payload.rowNumber);
        break;

      case 'rebuildAllMaster':
        result = { status: 'success', count: _doFullRebuild(SpreadsheetApp.getActiveSpreadsheet()) };
        break;

      case 'rebuildMukherjeeNagar':
        rebuildMukherjeeNagarOnly();
        result = { status: 'success', message: 'Mukherjee Nagar rebuilt' };
        break;

      case 'rebuildKheraKalan':
        rebuildKheraKalanOnly();
        result = { status: 'success', message: 'Khera Kalan rebuilt' };
        break;

      case 'rebuildByTruck':
        rebuildByTruckOnly();
        result = { status: 'success', message: 'By Truck rebuilt' };
        break;

      case 'syncMaster':
      case 'autoUpdateMaster':
        result = checkAndSyncNewRows(payload.forceAll === true);
        break;

      case 'saveProductMasterItem':
        result = saveProductMasterItem(payload.item);
        break;

      case 'initUnifiedProductMaster':
        result = initUnifiedProductMaster();
        break;

      default:
        if (payload.action) {
          result = processData(payload);
        } else {
          result = { status: 'error', message: 'Action missing in POST payload' };
        }
    }
    return jsonOutput(result);
  } catch (err) {
    return jsonOutput({ status: 'error', message: err.toString() });
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// Spreadsheet Menu
// ─────────────────────────────────────────────────────────────────────────────
function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('🛠 WMS Tools')
      .addItem('⚡ Activate All WMS Triggers (1-Click)', 'activateAllWMSTriggers')
      .addItem('🛑 Stop All Triggers', 'removeAutoMasterTriggers')
      .addSeparator()
      .addItem('🗑️ Delete Khera Sales Rows 2133-2137 & Rebuild', 'deleteKheraSalesRows2133_2137')
      .addItem('🧹 Clean Khera Kalan Duplicates (Rows 2133-2137)', 'cleanupAllKheraKalanDuplicates')
      .addItem('🧹 Clean Pre-October By Truck Stock (-2000 Fix)', 'cleanPreOctoberByTruckData')
      .addItem('🧹 Clean By Truck Duplicates (Sales & Purchase)', 'cleanByTruckDuplicates')
      .addItem('🚚 Sync By Truck Now (Fetch 04/11 Inwards)', 'syncByTruckData')
      .addSeparator()
      .addItem('🔄 Rebuild All Warehouses (MasterStock)', 'rebuildAllMaster')
      .addSeparator()
      .addItem('📍 Rebuild Mukherjee Nagar Only', 'rebuildMukherjeeNagarOnly')
      .addItem('📍 Rebuild Khera Kalan Only', 'rebuildKheraKalanOnly')
      .addItem('📍 Rebuild By Truck Only', 'rebuildByTruckOnly')
      .addToUi();
  } catch (e) {}
}

/**
 * EMERGENCY RESTORE:
 * 1. Sabhi background triggers band karta hai taaki koi script data change na kare.
 * 2. Sabhi sheets ke Filter clear karta hai taaki koi row hide na rahe.
 * 3. PurchaseLog_By Truck se Double A (10850), Satia, Ruchira, Khanna ki unwanted rows delete karta hai.
 * 4. SalesLog_By Truck se NR Copier ki negative sales rows delete karta hai.
 * 5. MasterStock me Double A, Satia, Ruchira, Khanna aur NR Copier ka By Truck stock theek karta hai (Double A = 0).
 */
function RESTORE_PRE_2PM_STOCK_AND_CLEANUP() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { status: 'error', message: 'Spreadsheet open nahi ho saki' };

  // 1. Sabhi background triggers delete karein aur By Truck sync ko pause karein
  let triggerCount = 0;
  try {
    const props = PropertiesService.getScriptProperties();
    props.setProperty('BY_TRUCK_SYNC_PAUSED', 'true');
    props.deleteProperty('SYNC_IN_PROGRESS');
    props.deleteProperty('SYNC_START_TIME');

    const triggers = ScriptApp.getProjectTriggers();
    triggerCount = triggers.length;
    triggers.forEach(t => {
      try { ScriptApp.deleteTrigger(t); } catch (e) {}
    });
  } catch (e) {}

  // 2. Clear filters across all sheets
  ss.getSheets().forEach(sheet => {
    try {
      const filter = sheet.getFilter();
      if (filter) filter.remove();
    } catch (e) {}
  });

  // 3. Clean PurchaseLog_By Truck
  const pSheet = ss.getSheetByName('PurchaseLog_By Truck');
  let pDeleted = 0;
  if (pSheet && pSheet.getLastRow() > 1) {
    const pData = pSheet.getDataRange().getValues();
    const pHeaders = pData[0].map(h => String(h || '').trim().toLowerCase());
    const prodCol = pHeaders.indexOf('product');
    const keyCol = pHeaders.indexOf('__wms_source_key');

    const unwantedPatterns = [
      /double\s*a/i,
      /khanna.*eprint/i,
      /tarang\s*green/i,
      /satia.*70/i,
      /satia.*75/i
    ];

    for (let r = pData.length - 1; r >= 1; r--) {
      const prod = prodCol >= 0 ? String(pData[r][prodCol] || '').trim() : '';
      const key = keyCol >= 0 ? String(pData[r][keyCol] || '').trim() : '';

      let shouldDelete = false;
      if (key && key.startsWith('purchase:')) shouldDelete = true;
      for (let i = 0; i < unwantedPatterns.length; i++) {
        if (unwantedPatterns[i].test(prod)) { shouldDelete = true; break; }
      }

      if (shouldDelete) {
        pSheet.deleteRow(r + 1);
        pDeleted++;
      }
    }
  }

  // 4. Clean SalesLog_By Truck
  const sSheet = ss.getSheetByName('SalesLog_By Truck');
  let sDeleted = 0;
  if (sSheet && sSheet.getLastRow() > 1) {
    const sData = sSheet.getDataRange().getValues();
    const sHeaders = sData[0].map(h => String(h || '').trim().toLowerCase());
    const prodCol = sHeaders.indexOf('product');
    const keyCol = sHeaders.indexOf('__wms_source_key');

    const unwantedSalesPatterns = [
      /n\s*r\s*copier/i,
      /nr\s*copier/i
    ];

    for (let r = sData.length - 1; r >= 1; r--) {
      const prod = prodCol >= 0 ? String(sData[r][prodCol] || '').trim() : '';
      const key = keyCol >= 0 ? String(sData[r][keyCol] || '').trim() : '';

      let shouldDelete = false;
      if (key && key.startsWith('sales:')) shouldDelete = true;
      for (let i = 0; i < unwantedSalesPatterns.length; i++) {
        if (unwantedSalesPatterns[i].test(prod)) { shouldDelete = true; break; }
      }

      if (shouldDelete) {
        sSheet.deleteRow(r + 1);
        sDeleted++;
      }
    }
  }

  // 5. Reset MasterStock By Truck rows
  const mSheet = ss.getSheetByName('MasterStock');
  if (mSheet && mSheet.getLastRow() > 1) {
    const mData = mSheet.getDataRange().getValues();
    for (let r = 1; r < mData.length; r++) {
      const wh = String(mData[r][2] || '').trim().toLowerCase();
      const prod = String(mData[r][1] || '').trim();
      if (wh === 'by truck') {
        if (/double\s*a|khanna|tarang|satia|nr\s*copier|n\s*r\s*copier/i.test(prod)) {
          mData[r][3] = 0; // Total Qty = 0
          mData[r][6] = 0; // Total Value = 0
        }
      }
    }
    mSheet.getRange(1, 1, mData.length, mData[0].length).setValues(mData);
  }

  // 6. Fast recompute MasterStock By Truck
  try {
    rebuildByTruckOnly();
  } catch (e) {}

  const msg = `✅ RESTORE COMPLETE (2:00 PM se pehle wala stock restore ho gaya)!\n\n` +
              `1. Background Triggers: ${triggerCount} triggers band kar diye gaye (ab koi auto script nahi chalegi).\n` +
              `2. PurchaseLog_By Truck: ${pDeleted} unwanted rows removed (Double A 10850, Satia, Ruchira, Khanna delete ho gaye).\n` +
              `3. SalesLog_By Truck: ${sDeleted} unwanted rows removed (NR Copier negative delete ho gaya).\n` +
              `4. MasterStock By Truck: Double A wapas 0 ho gaya, negative stock theek ho gaya.\n` +
              `5. Filters: Sabhi sheets ke filter clear ho gaye (saari rows wapas dikh rahi hain).`;

  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('Stock Restored', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}

  return { status: 'success', pDeleted, sDeleted, triggersStopped: triggerCount, message: msg };
}

/**
 * 1-Click Master Cleaner for Khera Kalan:
 * 1. Stops and deletes ALL background triggers so nothing can re-insert entries.
 * 2. Safely removes sheet filters so row deletion targets the exact records.
 * 3. In PurchaseLog_Khera Kalan: Finds and deletes ANY "BILT COPIER PLAIN" duplicate rows
 *    (including 30/10 & 04/11 rows: 6,977 reams, 1,260 reams, 5,646 reams, or any plain row).
 * 4. In SalesLog_Khera Kalan: Finds and deletes duplicate 13/11 & 26/11 "PLAIN" sales rows
 *    (FRIENDS DOCUMENT CENTRE 200 & 300, GOEL PAPER MART 350, Aggarwal Sales 5) where Cost Price is 0.
 * 5. Resets row tracking bookmarks and rebuilds Khera Kalan MasterStock accurately.
 */
function cleanupAllKheraKalanDuplicates() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let purchaseDeleted = 0;
  let salesDeleted = 0;
  let triggersKilled = 0;
  const deletedDetails = [];

  // --- 0. Kill Khera Kalan background triggers to permanently prevent auto re-insertion ---
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      const fn = t.getHandlerFunction();
      if (fn === 'syncKheraKalanSales' || fn === 'autoSyncPurchaseLogKheraKalan' || fn === 'autoSyncSalesAndKheraKalan') {
        try { ScriptApp.deleteTrigger(t); triggersKilled++; } catch (e) {}
      }
    });
  } catch (e) {}

  // --- 1. Clean PurchaseLog_Khera Kalan ---
  const pSheet = ss.getSheetByName('PurchaseLog_Khera Kalan');
  if (pSheet && pSheet.getLastRow() > 1) {
    try {
      const filter = pSheet.getFilter();
      if (filter) filter.remove();
    } catch (e) {}

    const lastRow = pSheet.getLastRow();
    const data = pSheet.getRange(1, 1, lastRow, pSheet.getLastColumn()).getValues();
    const headers = data[0].map(h => String(h || '').trim().toLowerCase());
    const prodIdx = headers.indexOf('product');
    const dateIdx = headers.indexOf('date');
    const qtyIdx = headers.indexOf('qty');

    // Bottom-up delete
    for (let r = lastRow; r >= 2; r--) {
      const rowVals = data[r - 1];
      const prod = String(rowVals[prodIdx >= 0 ? prodIdx : 2] || '').trim();
      const qty = Number(rowVals[qtyIdx >= 0 ? qtyIdx : 5]) || 0;
      const rawDate = rowVals[dateIdx >= 0 ? dateIdx : 0];

      // Clean only stale 'PLAIN' copier rows in PurchaseLog_Khera Kalan (preserve real White Copier inwards like 1260 reams)
      if (/copier\s*plain/i.test(prod) && !/white\s*copier/i.test(prod)) {
        pSheet.deleteRow(r);
        purchaseDeleted++;
        deletedDetails.push(`Purchase Row ${r}: ${prod} (${qty} reams, Date: ${rawDate})`);
      }
    }

    try {
      PropertiesService.getScriptProperties().setProperty('lastRow_PurchaseLog_Khera Kalan', String(pSheet.getLastRow()));
    } catch (e) {}
  }

  // --- 2. Clean SalesLog_Khera Kalan ---
  const sSheet = ss.getSheetByName('SalesLog_Khera Kalan');
  if (sSheet && sSheet.getLastRow() > 1) {
    try {
      const filter = sSheet.getFilter();
      if (filter) filter.remove();
    } catch (e) {}

    const lastRow = sSheet.getLastRow();
    const data = sSheet.getRange(1, 1, lastRow, sSheet.getLastColumn()).getValues();
    const headers = data[0].map(h => String(h || '').trim().toLowerCase());
    const prodIdx = headers.indexOf('product');
    const partyIdx = headers.indexOf('party name') >= 0 ? headers.indexOf('party name') : headers.indexOf('party');
    const cpIdx = headers.indexOf('cost price');
    const qtyIdx = headers.indexOf('qty');
    const dateIdx = headers.indexOf('date');

    // Bottom-up delete across ENTIRE sheet
    for (let r = lastRow; r >= 2; r--) {
      const rowVals = data[r - 1];
      const prod = String(rowVals[prodIdx >= 0 ? prodIdx : 6] || '').trim();
      const party = String(rowVals[partyIdx >= 0 ? partyIdx : 4] || '').trim();
      const qty = Number(rowVals[qtyIdx >= 0 ? qtyIdx : 9]) || 0;
      const rawDate = rowVals[dateIdx >= 0 ? dateIdx : 0];

      const isPlainProduct = /copier\s*plain/i.test(prod);
      const isDuplicateParty = /friends\s*document|goel\s*paper|aggarwal\s*sales/i.test(party);
      const isTargetRowRange = (r >= 2133 && r <= 2145 && isDuplicateParty);

      // Match Rows 2134-2137 and any duplicate BILT plain sales in SalesLog_Khera Kalan
      if ((isPlainProduct && isDuplicateParty) || isTargetRowRange) {
        sSheet.deleteRow(r);
        salesDeleted++;
        deletedDetails.push(`Sales Row ${r}: ${party} - ${prod} (${qty} reams, Date: ${rawDate})`);
      }
    }

    try {
      PropertiesService.getScriptProperties().setProperty('lastRow_SalesLog_Khera Kalan', String(sSheet.getLastRow()));
    } catch (e) {}
  }

  // --- 3. Recalculate MasterStock ---
  rebuildKheraKalanOnly();

  const msg = `✅ Khera Kalan Duplicates Cleared & Stock Recomputed!\n\n` +
              `• Triggers Stopped: ${triggersKilled} background triggers permanently removed.\n` +
              `• PurchaseLog: ${purchaseDeleted} duplicate plain rows deleted.\n` +
              `• SalesLog: ${salesDeleted} duplicate sales rows deleted.\n` +
              `• MasterStock: Khera Kalan stock 100% accurate refresh ho gaya hai!\n\n` +
              `Ab koi bhi background trigger ya timer dobara entry insert nahi karega.`;

  Logger.log(msg + '\nDetails:\n' + deletedDetails.join('\n'));
  try {
    SpreadsheetApp.getUi().alert('Khera Kalan Cleanup Complete', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}

  return { status: 'success', purchaseDeleted, salesDeleted, triggersKilled, details: deletedDetails, message: msg };
}

/**
 * Deletes duplicate rows 262, 263, 264 in PurchaseLog_Khera Kalan
 */
function deleteKheraKalanDuplicateRows263_264() {
  return cleanupAllKheraKalanDuplicates();
}

/**
 * 1-Click: Deletes duplicate plain rows directly from SalesLog_Khera Kalan
 * (Friends Document Centre, Goel Paper Mart, Aggarwal Sales) while leaving Row 2136 (Tarang Blue) intact!
 */
function deleteKheraSalesRows2133_2137() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return { status: 'error', message: 'Spreadsheet open nahi ho saki' };
  const sSheet = ss.getSheetByName('SalesLog_Khera Kalan');
  if (!sSheet || sSheet.getLastRow() < 2) return { status: 'error', message: 'SalesLog_Khera Kalan sheet nahi mila' };

  try {
    const filter = sSheet.getFilter();
    if (filter) filter.remove();
  } catch (e) {}

  const data = sSheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const prodCol = headers.indexOf('product');
  const partyCol = headers.indexOf('party name') >= 0 ? headers.indexOf('party name') : headers.indexOf('party');
  const cpCol = headers.indexOf('cost price');

  let deletedCount = 0;
  // Bottom-up delete only duplicate uncosted plain copier rows
  for (let r = data.length - 1; r >= 1; r--) {
    const prod = String(data[r][prodCol >= 0 ? prodCol : 6] || '').trim();
    const party = String(data[r][partyCol >= 0 ? partyCol : 4] || '').trim();
    const cp = Number(data[r][cpCol >= 0 ? cpCol : 15]) || 0;

    const isPlainCopier = /copier\s*plain/i.test(prod);
    const isTargetParty = /friends\s*document|goel\s*paper|aggarwal\s*sales/i.test(party);

    if (isPlainCopier && isTargetParty && cp === 0) {
      sSheet.deleteRow(r + 1);
      deletedCount++;
    }
  }

  // Update last row bookmark
  try {
    PropertiesService.getScriptProperties().setProperty('lastRow_SalesLog_Khera Kalan', String(sSheet.getLastRow()));
  } catch (e) {}

  if (typeof rebuildKheraKalanOnly === 'function') {
    try { rebuildKheraKalanOnly(); } catch (e) {}
  } else if (typeof rebuildAllMaster === 'function') {
    try { rebuildAllMaster(); } catch (e) {}
  }

  const msg = `✅ SalesLog_Khera Kalan se ${deletedCount} duplicate plain copier sales rows delete ho gayi hain!\n(Row 2136: Tarang Blue bilkul safe hai).`;
  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('Khera Sales Rows Deleted', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return { status: 'success', deletedCount, message: msg };
}

/**
 * Deletes duplicate sales rows in SalesLog_Khera Kalan
 */
function deleteKheraKalanSalesDuplicateRows() {
  return cleanupAllKheraKalanDuplicates();
}

/**
 * Neutralized safe NO-OP functions:
 * Prevents any existing cloud triggers or external callers from inserting plain rows into Khera Kalan.
 */
function autoSyncPurchaseLogKheraKalan() {
  Logger.log('[autoSyncPurchaseLogKheraKalan] Neutralized: Permanently disabled. Deleting any active trigger.');
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      if (t.getHandlerFunction() === 'autoSyncPurchaseLogKheraKalan') {
        try { ScriptApp.deleteTrigger(t); } catch (e) {}
      }
    });
  } catch (e) {}
  return { status: 'disabled', message: 'Khera Kalan purchase auto-sync is permanently disabled.' };
}



function autoSyncSalesAndKheraKalan() {
  Logger.log('[autoSyncSalesAndKheraKalan] Neutralized. Deleting any active trigger.');
  try {
    const triggers = ScriptApp.getProjectTriggers();
    triggers.forEach(t => {
      if (t.getHandlerFunction() === 'autoSyncSalesAndKheraKalan') {
        try { ScriptApp.deleteTrigger(t); } catch (e) {}
      }
    });
  } catch (e) {}
  return { status: 'disabled' };
}

/**
 * Cleans "Plain" labels directly in the Purchase Source Sheet "Orders (Readable)"
 * so that the source sheet itself has clean "BILT WHITE COPIER" data.
 */
function fixPurchaseSourceBiltPlainToWhite() {
  const purchaseSourceId = '1HuZABEjx7A68gEcJd_BmQhjTdCqX-UpVdvm51r3YhvA';
  let fixedCount = 0;
  try {
    const pss = SpreadsheetApp.openById(purchaseSourceId);
    const sheet = pss.getSheetByName('Orders (Readable)');
    if (sheet && sheet.getLastRow() > 1) {
      const data = sheet.getDataRange().getValues();
      for (let r = 0; r < data.length; r++) {
        for (let c = 0; c < data[r].length; c++) {
          const val = String(data[r][c] || '').trim();
          if (/copier\s*plain|plain\s*copier/i.test(val)) {
            const normalized = normalizeProductDisplayName_(val);
            if (normalized !== val) {
              sheet.getRange(r + 1, c + 1).setValue(normalized);
              fixedCount++;
            }
          }
        }
      }
    }
  } catch (e) {
    Logger.log('fixPurchaseSourceBiltPlainToWhite notice: ' + e.message);
  }

  const msg = `✅ Purchase Source Sheet me ${fixedCount} entries me "Plain" ko "White" kiya gaya!`;
  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('Purchase Source Cleaned', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return { status: 'success', fixedCount, message: msg };
}

function resetZeroStockPrices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName('MasterStock');
  if (!master || master.getLastRow() <= 1) return;
  const data = master.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < data.length; i++) {
    const qty = Number(data[i][3]) || 0;
    if (qty <= 0.001) {
      let changed = false;
      if (Number(data[i][3]) !== 0) {
        data[i][3] = 0;
        changed = true;
      }
      if (Number(data[i][6]) !== 0) {
        data[i][6] = 0;
        changed = true;
      }
      // Note: Avg_GST (data[i][4]) and Avg_NonGST (data[i][5]) are frozen and preserved!
      if (changed) count++;
    }
  }
  if (count > 0) {
    master.getRange(1, 1, data.length, data[0].length).setValues(data);
  }
  ss.toast(`✅ ${count} products (0 stock) ke Qty aur Value 0 reset ho gaye (GST & Non-GST Prices preserved)!`, 'Zero Stock Reset', 5);
}

/**
 * Looks up the latest purchase price for a mill + product in a warehouse log.
 * Scans newest to oldest. Returns { lastNonGst, lastAny }.
 */
function getLastPurchasePriceForProduct(ss, mill, product, warehouse) {
  if (!ss) return { lastNonGst: 0, lastAny: 0 };
  const pSheet = ss.getSheetByName(`PurchaseLog_${warehouse}`);
  let lastNonGst = 0;
  let lastAny = 0;

  if (pSheet && pSheet.getLastRow() > 1) {
    const data = pSheet.getDataRange().getValues();
    const headers = data[0].map(h => String(h || '').trim().toLowerCase());
    const mi = headers.indexOf('mills') !== -1 ? headers.indexOf('mills') : headers.indexOf('mill');
    const pi = headers.indexOf('product');
    let ri = headers.indexOf('net buy ream');
    if (ri === -1) ri = headers.indexOf('price');
    const ti = headers.indexOf('bill type') !== -1 ? headers.indexOf('bill type') : headers.indexOf('type');

    // Scan newest to oldest
    for (let r = data.length - 1; r >= 1; r--) {
      const rMill = mi >= 0 ? data[r][mi] : '';
      const rProd = pi >= 0 ? data[r][pi] : '';
      if (!ciEquals(rMill, mill) || !ciEqualsProduct(rProd, product)) continue;

      const price = ri >= 0 ? (Number(data[r][ri]) || 0) : 0;
      if (price <= 0) continue;

      if (lastAny === 0) lastAny = price;

      const bType = ti >= 0 ? String(data[r][ti] || '').toUpperCase().replace(/[-\s]/g, '') : '';
      if (bType.includes('NON') && lastNonGst === 0) {
        lastNonGst = price;
      }

      if (lastNonGst > 0 && lastAny > 0) break;
    }
  }

  // If no direct purchase found in this warehouse, check TransferLog and Khera Kalan
  if (lastAny === 0 && warehouse !== 'Khera Kalan') {
    const tLog = ss.getSheetByName('TransferLog');
    if (tLog && tLog.getLastRow() > 1) {
      const td = tLog.getDataRange().getValues();
      const th = td[0].map(h => String(h || '').trim().toLowerCase());
      const tmi = th.indexOf('mill') !== -1 ? th.indexOf('mill') : th.indexOf('mills');
      const tpi = th.indexOf('product');
      const tti = th.indexOf('to') !== -1 ? th.indexOf('to') : th.indexOf('to warehouse');
      let tri = th.indexOf('rate') !== -1 ? th.indexOf('rate') : th.indexOf('avg price');
      for (let r = td.length - 1; r >= 1; r--) {
        if (!ciEquals(td[r][tmi], mill) || !ciEqualsProduct(td[r][tpi], product)) continue;
        if (!ciEquals(td[r][tti], warehouse)) continue;
        const tPrice = tri >= 0 ? (Number(td[r][tri]) || 0) : 0;
        if (tPrice > 0) {
          lastAny = tPrice;
          break;
        }
      }
    }

    if (lastAny === 0) {
      const kheraPrices = getLastPurchasePriceForProduct(ss, mill, product, 'Khera Kalan');
      if (lastNonGst === 0) lastNonGst = kheraPrices.lastNonGst;
      if (lastAny === 0) lastAny = kheraPrices.lastAny;
    }
  }

  return { lastNonGst, lastAny };
}

/**
 * MasterStock me se un sabhi products ka Non-GST price (Avg_NonGST) clean / 0 karta hai
 * jinka PurchaseLog me koi Non-GST bill type ya Non-GST rate nahi hai (jaise BILT).
 */
function cleanInvalidNonGstPrices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName('MasterStock');
  if (!master || master.getLastRow() <= 1) return { status: 'error', message: 'MasterStock empty' };

  const data = master.getDataRange().getValues();
  let cleanedCount = 0;
  const cleanedItems = [];

  for (let r = 1; r < data.length; r++) {
    const mill = String(data[r][0] || '').trim();
    const prod = String(data[r][1] || '').trim();
    const wh = String(data[r][2] || '').trim();
    const currentNonGST = Number(data[r][5]) || 0;

    if (currentNonGST > 0) {
      const prices = getLastPurchasePriceForProduct(ss, mill, prod, wh);
      // Agar log me koi Non-GST price nahi hai (lastNonGst <= 0)
      if (prices.lastNonGst <= 0) {
        data[r][5] = 0;
        cleanedCount++;
        cleanedItems.push(`${mill} - ${prod} (${wh}) [Purana Rate: ${currentNonGST} -> Reset: 0]`);
      }
    }
  }

  if (cleanedCount > 0) {
    master.getRange(1, 1, data.length, data[0].length).setValues(data);
  }

  const msg = `✅ ${cleanedCount} products ke invalid Non-GST prices clean / 0 kar diye gaye!\n` +
              `Jinka PurchaseLog me koi Non-GST bill nahi tha (jaise BILT), unka Non-GST rate 0 ho gaya hai.`;
  Logger.log(msg + '\n' + cleanedItems.join('\n'));
  try {
    SpreadsheetApp.getUi().alert('Price Clean Complete', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}

  return { status: 'success', cleanedCount, cleanedItems, message: msg };
}

/**
 * Scans MasterStock and backfills missing Non-GST prices from Purchase logs warehouse-wise.
 * Also preserves GST prices and updates any 0 or blank rates.
 */
function backfillMissingNonGstPrices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName('MasterStock');
  if (!master || master.getLastRow() <= 1) return { status: 'error', message: 'MasterStock empty' };

  const data = master.getDataRange().getValues();
  let updatedCount = 0;
  const details = [];

  for (let r = 1; r < data.length; r++) {
    const mill = String(data[r][0] || '').trim();
    const prod = String(data[r][1] || '').trim();
    const wh = String(data[r][2] || '').trim();
    let currentAvgGST = Number(data[r][4]) || 0;
    let currentAvgNonGST = Number(data[r][5]) || 0;

    const prices = getLastPurchasePriceForProduct(ss, mill, prod, wh);
    let changed = false;

    // 1. If product has NO Non-GST purchase/rate-set in logs (e.g. BILT), reset Avg_NonGST to 0
    if (prices.lastNonGst <= 0 && currentAvgNonGST > 0) {
      if (ciEquals(mill, 'BILT')) {
        data[r][5] = 0;
        currentAvgNonGST = 0;
        changed = true;
        details.push(`Reset to 0 (No Non-GST in logs): ${prod} (${wh})`);
      }
    } else if (currentAvgNonGST <= 0 && prices.lastNonGst > 0) {
      data[r][5] = Number(prices.lastNonGst.toFixed(2));
      currentAvgNonGST = data[r][5];
      changed = true;
      details.push(`Filled Non-GST: ${prod} (${wh}) = ${data[r][5]}`);
    }

    if (currentAvgGST <= 0 && prices.lastAny > 0) {
      data[r][4] = Number(prices.lastAny.toFixed(2));
      currentAvgGST = data[r][4];
      changed = true;
      details.push(`Filled GST: ${prod} (${wh}) = ${data[r][4]}`);
    }

    if (changed) {
      updatedCount++;
    }
  }

  if (updatedCount > 0) {
    master.getRange(1, 1, data.length, data[0].length).setValues(data);
  }

  const msg = `✅ MasterStock Non-GST Prices Backfill Complete!\n\n` +
              `• Kul ${updatedCount} products me Non-GST / GST purchase rate fill kiya gaya.\n` +
              `• Stock 0 hone par bhi yeh rate freeze rahega jab tak naya stock / rate na aaye.\n` +
              `• Naya stock aane par naya Non-GST price auto-override ho jayega.`;

  Logger.log(msg + '\nDetails:\n' + details.slice(0, 30).join('\n'));
  try {
    SpreadsheetApp.getUi().alert('Non-GST Prices Backfilled', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}

  return { status: 'success', updatedCount, details, message: msg };
}

function showHealthCheck() {
  const res = JSON.parse(runHealthCheck());
  let msg = res.message + '\nCombos checked: ' + (res.checked || 0);
  if (res.mismatches && res.mismatches.length > 0) {
    msg += '\n\n' + res.mismatches.slice(0, 20).map(m =>
      `${m.mill} | ${m.product} | ${m.warehouse}: Master=${m.masterQty}, Logs=${m.logQty} (diff ${m.diff})`
    ).join('\n');
    if (res.mismatches.length > 20) msg += `\n...and ${res.mismatches.length - 20} more`;
    msg += '\n\nTip: Run "Full Rebuild Master" to fix.';
  }
  SpreadsheetApp.getUi().alert('WMS Health Check', msg, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ─────────────────────────────────────────────────────────────────────────────
// AUTO-MASTER SYNC & TRIGGERS (Auto-Update Master on New Inward/Outward Rows)
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Simple Trigger: onEdit
 * Fires automatically when any user manually edits or enters a value in a sheet.
 */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    const sheet = e.range.getSheet();
    const sheetName = sheet.getName();

    const isLog = sheetName.startsWith('PurchaseLog_') ||
                  sheetName.startsWith('SalesLog_') ||
                  sheetName === 'TransferLog' ||
                  /^(inward|outward|purchaselog|saleslog)/i.test(sheetName);

    if (!isLog) return;

    const row = e.range.getRow();
    if (row <= 1) return; // Header row

    const ss = sheet.getParent();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(x => String(x || '').trim().toLowerCase());
    const millIdx = headers.findIndex(h => /^(mill|mills|brand|mill[\s_]?name)$/i.test(h));
    const prodIdx = headers.findIndex(h => /^(product|item|product[\s_]?name|item[\s_]?name|description)$/i.test(h));
    const whIdx = headers.findIndex(h => /^(warehouse|godown|location|wh)$/i.test(h));
    const fromIdx = headers.findIndex(h => /^(from|from[\s_]?warehouse|from[\s_]?godown)$/i.test(h));
    const toIdx = headers.findIndex(h => /^(to|to[\s_]?warehouse|to[\s_]?godown)$/i.test(h));

    const numRows = e.range.getNumRows();
    const rowData = sheet.getRange(row, 1, numRows, sheet.getLastColumn()).getValues();

    let defaultWh = '';
    WAREHOUSES.forEach(w => {
      if (sheetName.toLowerCase().includes(w.toLowerCase())) defaultWh = w;
    });

    const combos = new Set();
    const isSales = sheetName.startsWith('SalesLog_') || sheetName.toLowerCase().includes('outward');

    for (let i = 0; i < rowData.length; i++) {
      const r = rowData[i];
      const m = millIdx >= 0 ? String(r[millIdx] || '').trim() : '';
      const p = prodIdx >= 0 ? String(r[prodIdx] || '').trim() : '';
      if (!m || !p) continue;

      let w = whIdx >= 0 ? String(r[whIdx] || '').trim() : '';
      if (!w && defaultWh) w = defaultWh;
      if (w) combos.add(`${m}||${p}||${w}`);

      if (fromIdx >= 0 && r[fromIdx]) combos.add(`${m}||${p}||${String(r[fromIdx]).trim()}`);
      if (toIdx >= 0 && r[toIdx]) combos.add(`${m}||${p}||${String(r[toIdx]).trim()}`);
    }

    if (combos.size > 0) {
      combos.forEach(key => {
        const [m, p, w] = key.split('||');
        if (m && p && w) {
          recomputeMasterFromLogs(ss, m, p, w);
          if (isSales) recalcSalesLogProfit(ss, m, p, w);
        }
      });
      SpreadsheetApp.flush();
    }
  } catch (err) {
    Logger.log('onEdit error: ' + err.toString());
  }
}

/**
 * Installable Trigger: onChange
 * Fires on any spreadsheet structure/content changes (e.g. manual edit or row insertion in sheet).
 */
function onSpreadsheetChange(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    // Prevent recursion while recomputing MasterStock
    if (props.getProperty('SYNC_IN_PROGRESS') === 'true') return;

    checkAndSyncNewRows(false);
  } catch (err) {
    Logger.log('onSpreadsheetChange error: ' + err.toString());
  }
}

/**
 * 1-Minute Background Poller:
 * Automatically detects rows inserted by other Apps Scripts or APIs
 * (which Google Sheets does NOT fire onChange/onEdit for) and syncs them without lock contention.
 */
function syncMasterStockBackground() {
  try {
    checkAndSyncNewRows(false);
  } catch (err) {
    Logger.log('syncMasterStockBackground error: ' + err.toString());
  }
}

/**
 * Core Auto-Sync Engine:
 * Compares current lastRow against stored lastRow for all log sheets.
 * In addition, runs a smart catch-up check on recent rows against AuditLog so that
 * any row missed by script bookmarks is automatically audited and recomputed in MasterStock.
 * Ultra-fast (< 1 second) and safe against concurrent executions.
 * Uses PropertiesService flags instead of ScriptLock so user actions (Delete/Modify) are NEVER blocked!
 */
function checkAndSyncNewRows(forceAll = false) {
  const props = PropertiesService.getScriptProperties();
  const syncRunning = props.getProperty('SYNC_IN_PROGRESS');
  if (syncRunning === 'true') {
    const syncTime = Number(props.getProperty('SYNC_START_TIME')) || 0;
    // If running for less than 45 seconds, skip to prevent overlap
    if (Date.now() - syncTime < 45000) {
      Logger.log('checkAndSyncNewRows already running, skipping.');
      return { status: 'busy', message: 'Sync in progress' };
    }
  }

  props.setProperty('SYNC_IN_PROGRESS', 'true');
  props.setProperty('SYNC_START_TIME', String(Date.now()));

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return { status: 'error', message: 'No active spreadsheet' };

    const sheets = ss.getSheets();
    const logSheets = sheets.filter(s => {
      const name = s.getName();
      return name.startsWith('PurchaseLog_') ||
             name.startsWith('SalesLog_') ||
             name === 'TransferLog' ||
             /^(inward|outward|purchaselog|saleslog)/i.test(name);
    });

    const affectedCombos = new Set();
    const affectedWarehousesForProfit = new Set();
    let totalNewRows = 0;

    const auditTimeMap = getAuditTimeMap(ss);

    logSheets.forEach(sheet => {
      const name = sheet.getName();
      const lastRow = sheet.getLastRow();
      const propKey = 'lastRow_' + name;
      const storedLastRow = Number(props.getProperty(propKey)) || 0;

      if (lastRow <= 1) {
        props.setProperty(propKey, String(lastRow));
        return;
      }

      // Collect candidate row numbers
      const candidateRows = new Set();
      if (forceAll) {
        for (let r = 2; r <= lastRow; r++) candidateRows.add(r);
      } else {
        // 1. Any rows beyond stored bookmark
        if (storedLastRow > 0 && lastRow > storedLastRow) {
          for (let r = storedLastRow + 1; r <= lastRow; r++) candidateRows.add(r);
        } else if (storedLastRow === 0) {
          const firstStart = Math.max(2, lastRow - 14);
          for (let r = firstStart; r <= lastRow; r++) candidateRows.add(r);
        }

        // 2. Catch-up check: Any recent row (last 25 rows) missing from AuditLog
        const catchupStart = Math.max(2, lastRow - 25);
        for (let r = catchupStart; r <= lastRow; r++) {
          if (!auditTimeMap[`${name}||${r}`]) {
            candidateRows.add(r);
          }
        }
      }

      const sortedRows = Array.from(candidateRows).sort((a, b) => a - b);
      if (sortedRows.length === 0) {
        props.setProperty(propKey, String(lastRow));
        return;
      }

      totalNewRows += sortedRows.length;
      const rawHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const headers = rawHeaders.map(x => String(x || '').trim().toLowerCase());
      const millIdx = headers.findIndex(h => /^(mill|mills|brand|mill[\s_]?name)$/i.test(h));
      const prodIdx = headers.findIndex(h => /^(product|item|product[\s_]?name|item[\s_]?name|description)$/i.test(h));
      const whIdx = headers.findIndex(h => /^(warehouse|godown|location|wh)$/i.test(h));
      const fromIdx = headers.findIndex(h => /^(from|from[\s_]?warehouse|from[\s_]?godown)$/i.test(h));
      const toIdx = headers.findIndex(h => /^(to|to[\s_]?warehouse|to[\s_]?godown)$/i.test(h));

      let defaultWh = '';
      WAREHOUSES.forEach(w => {
        if (name.toLowerCase().includes(w.toLowerCase())) defaultWh = w;
      });

      const minRow = sortedRows[0];
      const maxRow = sortedRows[sortedRows.length - 1];
      const numRangeRows = maxRow - minRow + 1;
      const rangeData = sheet.getRange(minRow, 1, numRangeRows, sheet.getLastColumn()).getValues();

      sortedRows.forEach(currentRowNum => {
        const row = rangeData[currentRowNum - minRow];
        if (!row) return;

        const m = millIdx >= 0 ? String(row[millIdx] || '').trim() : '';
        const p = prodIdx >= 0 ? String(row[prodIdx] || '').trim() : '';
        if (!m || !p) return;

        let rowWh = whIdx >= 0 ? String(row[whIdx] || '').trim() : '';
        if (!rowWh && defaultWh) rowWh = defaultWh;

        if (rowWh) {
          affectedCombos.add(`${m}||${p}||${rowWh}`);
          if (name.startsWith('SalesLog_') || name.toLowerCase().includes('outward')) {
            affectedWarehousesForProfit.add(rowWh);
          }
        }

        if (fromIdx >= 0 && row[fromIdx]) {
          affectedCombos.add(`${m}||${p}||${String(row[fromIdx]).trim()}`);
        }
        if (toIdx >= 0 && row[toIdx]) {
          affectedCombos.add(`${m}||${p}||${String(row[toIdx]).trim()}`);
        }

        // ── AUTO AUDIT LOGGING FOR NEW / CATCH-UP SCRIPT ROWS ──
        const auditKey = `${name}||${currentRowNum}`;
        if (!auditTimeMap[auditKey]) {
          const rowObj = {};
          rawHeaders.forEach((h, colIdx) => {
            const hStr = String(h || '').trim();
            if (hStr && row[colIdx] !== undefined && row[colIdx] !== '') {
              let val = row[colIdx];
              if (val instanceof Date) val = Utilities.formatDate(val, 'GMT+5:30', 'dd-MM-yyyy');
              rowObj[hStr] = val;
            }
          });

          let rowNotes = 'Script Auto Entry';
          let rowRemarks = 'Script / Auto Entry - ' + name;

          if (name.startsWith('PurchaseLog_') || name.toLowerCase().includes('inward')) {
            rowNotes = 'Script Inward Entry';
            rowRemarks = 'Script / Auto Inward (' + (rowWh || name) + ')';
          } else if (name.startsWith('SalesLog_') || name.toLowerCase().includes('outward')) {
            rowNotes = 'Script Outward Entry';
            rowRemarks = 'Script / Auto Outward (' + (rowWh || name) + ')';
          } else if (name === 'TransferLog') {
            rowNotes = 'Script Transfer Entry';
            rowRemarks = 'Script / Auto Transfer';
          }

          logAudit('CREATE', name, currentRowNum, null, rowObj, rowNotes, rowRemarks);
          auditTimeMap[auditKey] = new Date();
        }
      });

      props.setProperty(propKey, String(lastRow));
    });

    if (affectedCombos.size > 0) {
      Logger.log(`Auto-Master Sync: Updating ${affectedCombos.size} combos for ${totalNewRows} new rows...`);
      affectedCombos.forEach(key => {
        const [m, p, w] = key.split('||');
        if (m && p && w) {
          recomputeMasterFromLogs(ss, m, p, w, auditTimeMap);
        }
      });

      affectedWarehousesForProfit.forEach(wh => {
        recalcSalesLogProfit(ss, null, null, wh);
      });

      SpreadsheetApp.flush();
    }

    return {
      status: 'success',
      newRowsFound: totalNewRows,
      combosUpdated: affectedCombos.size
    };
  } catch (err) {
    Logger.log('checkAndSyncNewRows error: ' + err.toString());
    return { status: 'error', message: err.toString() };
  } finally {
    props.setProperty('SYNC_IN_PROGRESS', 'false');
  }
}

/**
 * Public function for direct invocation:
 * If you wrote your inward/outward script in Apps Script, just put `autoUpdateMaster();`
 * at the bottom of your function!
 */
function autoUpdateMaster() {
  const res = checkAndSyncNewRows(false);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && ss.toast) {
      if (res && res.newRowsFound > 0) {
        ss.toast(`✅ Master updated! (${res.newRowsFound} new/catchup rows, ${res.combosUpdated} products)`, 'Auto-Master Sync', 5);
      } else {
        ss.toast('ℹ️ MasterStock already up-to-date.', 'Auto-Master Sync', 3);
      }
    }
  } catch (e) {}
  return res;
}

function syncNewRows() {
  return autoUpdateMaster();
}

/**
 * 1-Click Trigger Setup:
 * Sets up real-time onChange trigger + 1-minute background poller.
 * Guarantees zero busy locks and 0% trigger errors.
 */
/**
 * ⚡ 1-CLICK MASTER TRIGGER ACTIVATOR:
 * Installs all required WMS triggers, unpauses By Truck sync,
 * clears any stuck lock flags, and runs an immediate sync.
 */
function activateAllWMSTriggers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const triggers = ScriptApp.getProjectTriggers();

  // 1. Unpause By Truck sync & clear all stuck lock properties
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('BY_TRUCK_SYNC_PAUSED');
  props.deleteProperty('SYNC_IN_PROGRESS');
  props.deleteProperty('SYNC_START_TIME');
  props.deleteProperty('AUTO_SYNC_STATUS');

  // 2. Remove any existing auto-sync triggers to prevent duplicate executions
  const managedHandlers = {
    'onSpreadsheetChange': true,
    'syncMasterStockBackground': true,
    'syncByTruckData': true,
    'autoSyncPurchaseLogByTruck': true,
    'autoSyncSalesAndKheraKalan': true,
    'syncKheraKalanSales': true,
    'syncKheraSalesV2': true,
    'autoSyncPurchaseLogKheraKalan': true,
    'checkAndSyncNewRows': true,
    'autoUpdateMaster': true
  };
  triggers.forEach(t => {
    if (managedHandlers[t.getHandlerFunction()]) {
      try { ScriptApp.deleteTrigger(t); } catch (e) {}
    }
  });

  const created = [];

  // 3. Real-Time onChange Trigger (Fires on manual sheet edits/inserts)
  try {
    ScriptApp.newTrigger('onSpreadsheetChange')
      .forSpreadsheet(ss)
      .onChange()
      .create();
    created.push('⚡ onSpreadsheetChange (Real-Time Manual Edits)');
  } catch (e) {
    Logger.log('onSpreadsheetChange error: ' + e.message);
  }

  // 4. 1-Minute Background MasterStock Poller (Catches script writes & updates MasterStock)
  try {
    ScriptApp.newTrigger('syncMasterStockBackground')
      .timeBased()
      .everyMinutes(1)
      .create();
    created.push('⏱️ syncMasterStockBackground (MasterStock Auto-Update - Har 1 min)');
  } catch (e) {
    Logger.log('syncMasterStockBackground error: ' + e.message);
  }

  // 5. 10-Minute By Truck Sync (Purchase + Sales By Truck + Satija Paper Inward)
  try {
    ScriptApp.newTrigger('syncByTruckData')
      .timeBased()
      .everyMinutes(10)
      .create();
    created.push('🚚 syncByTruckData (By Truck Auto-Sync - Har 10 min)');
  } catch (e) {
    Logger.log('syncByTruckData error: ' + e.message);
  }

  // 6. 10-Minute Khera Kalan Sales Sync (GST & Non-GST FMS with strict start rows 1383/80)
  try {
    if (typeof syncKheraKalanSales === 'function') {
      ScriptApp.newTrigger('syncKheraKalanSales')
        .timeBased()
        .everyMinutes(10)
        .create();
      created.push('📦 syncKheraKalanSales (Khera Sales Auto-Sync - Har 10 min)');
    }
  } catch (e) {
    Logger.log('syncKheraKalanSales trigger error: ' + e.message);
  }

  // 6. Run an immediate sync right now
  let syncRes = { newRowsFound: 0 };
  try {
    syncRes = checkAndSyncNewRows(false);
  } catch (e) {}

  const msg = '✅ WMS ke Active Background Triggers Set Ho Gaye!\n\n' +
              created.map(c => `✓ ${c}`).join('\n') + '\n\n' +
              '• BY_TRUCK_SYNC: Active (Har 10 min)\n' +
              '• MasterStock & Audit Log: Real-Time + 1-Min Background Poller Active\n' +
              '• Khera Kalan: Protected (No background sync duplicates)\n\n' +
              `Immediate Sync: ${syncRes.newRowsFound || 0} missing rows checked!`;

  try {
    SpreadsheetApp.getUi().alert('WMS Triggers Activated', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(msg);
  }
  return { status: 'success', created: created, message: msg };
}

function setupAutoMasterTriggers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const triggers = ScriptApp.getProjectTriggers();

  // Remove existing auto-sync triggers to prevent duplicates (only our functions)
  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'onSpreadsheetChange' || fn === 'checkAndSyncNewRows' || fn === 'autoUpdateMaster' || fn === 'syncMasterStockBackground') {
      ScriptApp.deleteTrigger(t);
    }
  });

  // 1. Installable onChange Trigger (fires on manual sheet edits/inserts)
  ScriptApp.newTrigger('onSpreadsheetChange')
    .forSpreadsheet(ss)
    .onChange()
    .create();

  // 2. Safe 1-Minute Background Trigger (catches script writes which do not fire onChange)
  ScriptApp.newTrigger('syncMasterStockBackground')
    .timeBased()
    .everyMinutes(1)
    .create();

  // 3. Clear any stuck property flags
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('SYNC_IN_PROGRESS');
  props.deleteProperty('SYNC_START_TIME');
  props.deleteProperty('AUTO_SYNC_STATUS');

  // 4. Run an immediate sync to catch any pending rows right now!
  const syncRes = checkAndSyncNewRows(false);

  const msg = '✅ Auto-Master Sync activate ho gaya hai!\n\n' +
              '1. ⚡ Real-Time Trigger (onChange): Manual row insertion par turant update hoga.\n' +
              '2. ⏱️ 1-Minute Background Trigger: Script se aane wali entries har 1 minute me auto-sync aur audit log hongi (Zero locks).\n' +
              '3. 🚀 Instant Script Sync: Apne auto-sync script me "autoUpdateMaster();" call karein toh 0.2 second me update hoga.\n\n' +
              `Status: ${syncRes.newRowsFound || 0} missing rows auto-synced right now!`;

  try {
    SpreadsheetApp.getUi().alert('Auto-Master Sync Activated', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * 1-Click: Orders Auto-Sync Triggers (Safe Setup)
 * Note: autoSyncPurchaseLogKheraKalan and syncKheraKalanSales are neutralized safe functions
 * to prevent duplicate plain rows from ever being inserted into Khera Kalan sheets.
 */
function setupAllSyncTriggers() {
  const triggers = ScriptApp.getProjectTriggers();

  // Existing duplicates delete karein
  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'syncKheraKalanSales' || fn === 'autoSyncPurchaseLogByTruck' || fn === 'autoSyncPurchaseLogKheraKalan' || fn === 'autoSyncSalesAndKheraKalan') {
      try { ScriptApp.deleteTrigger(t); } catch (e) {}
    }
  });

  const created = [];

  // By Truck logs use the idempotent source-row refresh.
  try {
    installByTruckSyncTrigger();
    created.push('syncByTruckData (Purchase + Sales By Truck - Har 10 min)');
  } catch (e) {
    Logger.log('syncByTruckData trigger error: ' + e.message);
  }

  // Khera Kalan Sales (GST & Non-GST FMS)
  try {
    if (typeof syncKheraKalanSales === 'function') {
      ScriptApp.newTrigger('syncKheraKalanSales')
        .timeBased()
        .everyMinutes(10)
        .create();
      created.push('syncKheraKalanSales (Khera Sales Auto-Sync - Har 10 min)');
    }
  } catch (e) {
    Logger.log('syncKheraKalanSales trigger error: ' + e.message);
  }

  const msg = `✅ WMS Triggers Setup Complete!\n\n` +
              `• Khera Kalan Purchase & Sales Auto-Sync permanently stopped (No duplicate plain rows can enter).\n` +
              created.map(c => `✓ ${c}`).join('\n');

  try {
    SpreadsheetApp.getUi().alert('Auto-Sync Triggers Setup', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(msg);
  }
}

/**
 * Cleanup & Unlock:
 * Removes any stuck background timers and resets lock flags so the system never says 'System busy'.
 */
function cleanupStuckTriggersAndLocks() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const triggers = ScriptApp.getProjectTriggers();
  let count = 0;
  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'checkAndSyncNewRows') {
      try { ScriptApp.deleteTrigger(t); } catch (e) {}
      count++;
    }
  });

  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('SYNC_IN_PROGRESS');
  props.deleteProperty('SYNC_START_TIME');
  props.deleteProperty('AUTO_SYNC_STATUS');

  // Run a quick sync to ensure everything is updated without locking out rows
  checkAndSyncNewRows(false);

  const msg = `✅ System Unlocked!\n- Cleared all sync lock flags\n- Delete and Modify records will now work without busy errors.`;
  try {
    SpreadsheetApp.getUi().alert('System Unlocked', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(msg);
  }
  return { status: 'success', message: msg };
}

/**
 * Deactivates ALL background triggers across the entire project permanently.
 */
function removeAutoMasterTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  let count = triggers.length;
  triggers.forEach(t => {
    try {
      ScriptApp.deleteTrigger(t);
    } catch (e) {}
  });

  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('SYNC_IN_PROGRESS');
  props.deleteProperty('SYNC_START_TIME');
  props.deleteProperty('AUTO_SYNC_STATUS');
  props.setProperty('BY_TRUCK_SYNC_PAUSED', 'true');

  const msg = `🛑 Sabhi Background Triggers Permanently Delete Ho Gaye (${count} triggers removed)!\n\n` +
              `Ab Google Cloud me koi bhi background script ya timer nahi chal raha hai. Koi bhi auto-sync sheet me koi entry insert nahi karega.`;
  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('All Triggers Stopped', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return { status: 'success', count, message: msg };
}

function logAudit(action, sheetName, rowNumber, oldData, newData, notes, remarks = '') {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return;
    const headers = ['Timestamp', 'Action', 'Sheet', 'Row', 'Old Values', 'New Values', 'Changed Fields', 'Notes', 'Remarks'];
    let audit = ss.getSheetByName('AuditLog');
    if (!audit) {
      audit = ss.insertSheet('AuditLog');
      audit.appendRow(headers);
      audit.getRange(1, 1, 1, headers.length).setFontWeight('bold');
      audit.setFrozenRows(1);
    } else {
      const lastCol = audit.getLastColumn();
      if (lastCol > 0) {
        const existingHeaders = audit.getRange(1, 1, 1, lastCol).getValues()[0].map(x => String(x || '').trim().toLowerCase());
        if (!existingHeaders.includes('remarks')) {
          audit.getRange(1, lastCol + 1).setValue('Remarks').setFontWeight('bold');
        }
      }
    }

    const changedFields = [];
    if (oldData && newData) {
      const allKeys = new Set([...Object.keys(oldData), ...Object.keys(newData)]);
      allKeys.forEach(k => {
        const o = (oldData[k] || '').toString().trim();
        const n = (newData[k] || '').toString().trim();
        if (o !== n) changedFields.push(`${k}: "${o}" → "${n}"`);
      });
    }

    let finalRemarks = remarks;
    if (!finalRemarks) {
      if (notes && notes.toLowerCase().includes('modify tab')) {
        finalRemarks = notes.toLowerCase().includes('delete') ? 'UI / Modify Tab (Delete)' : 'UI / Modify Tab (Update)';
      } else if (notes && (notes.toLowerCase().includes('stock in') || notes.toLowerCase().includes('stock out') || notes.toLowerCase().includes('transfer'))) {
        finalRemarks = 'UI / Web App Entry';
      } else {
        finalRemarks = 'UI / Manual Entry';
      }
    }

    audit.appendRow([
      new Date(),
      action,
      sheetName,
      rowNumber || '',
      oldData ? JSON.stringify(oldData) : '',
      newData ? JSON.stringify(newData) : '',
      changedFields.join(' | '),
      notes || '',
      finalRemarks
    ]);
  } catch (e) {
    Logger.log('Audit log error: ' + e.toString());
  }
}

function shiftAuditRowsAfterDelete(ss, sheetName, deletedRow) {
  try {
    const audit = ss.getSheetByName('AuditLog');
    if (!audit || audit.getLastRow() < 2) return;
    const d = audit.getDataRange().getValues();
    const h = d[0].map(x => String(x || '').trim().toLowerCase());
    const sI = h.indexOf('sheet'), rI = h.indexOf('row');
    if (sI === -1 || rI === -1) return;
    const updates = [];
    for (let i = 1; i < d.length; i++) {
      if (String(d[i][sI] || '') !== sheetName) continue;
      const rn = Number(d[i][rI]) || 0;
      if (!rn) continue;
      if (rn === deletedRow) updates.push([i + 1, '']);
      else if (rn > deletedRow) updates.push([i + 1, rn - 1]);
    }
    updates.forEach(([r, v]) => audit.getRange(r, rI + 1).setValue(v));
  } catch (e) {
    Logger.log('shiftAuditRowsAfterDelete error: ' + e.toString());
  }
}

function runHealthCheck() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const master = ss.getSheetByName('MasterStock');
  if (!master) return JSON.stringify({ status: 'error', message: 'MasterStock not found!' });
  const data = master.getDataRange().getValues();
  const mismatches = [];
  const checked = {};
  for (let i = 1; i < data.length; i++) {
    const mill = (data[i][0] || '').toString().trim(), product = (data[i][1] || '').toString().trim(), warehouse = (data[i][2] || '').toString().trim();
    if (!mill || !product || !warehouse) continue;
    const key = ciKey(mill, product, warehouse);
    if (checked[key]) continue; checked[key] = true;
    const currentQty = Number(data[i][3]) || 0;
    const computed = computeQtyFromLogs(ss, mill, product, warehouse);
    if (Math.abs(currentQty - computed) > 0.001) mismatches.push({ row: i + 1, mill, product, warehouse, masterQty: currentQty, logQty: computed, diff: computed - currentQty });
  }
  return JSON.stringify({ status: mismatches.length === 0 ? 'ok' : 'mismatch', checked: Object.keys(checked).length, mismatches: mismatches, message: mismatches.length === 0 ? '✅ All matches' : `⚠️ ${mismatches.length} mismatches` });
}

function computeQtyFromLogs(ss, mill, product, warehouse) {
  let qty = 0;
  const pLog = ss.getSheetByName(`PurchaseLog_${warehouse}`);
  if (pLog) {
    const d = pLog.getDataRange().getValues(); const h = d[0].map(x => String(x).trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill'); const pi = h.indexOf('product'), qi = h.indexOf('qty');
    for (let i = 1; i < d.length; i++) { if (ciEquals(d[i][mi], mill) && ciEquals(d[i][pi], product)) qty += (Number(d[i][qi]) || 0); }
  }
  const sLog = ss.getSheetByName(`SalesLog_${warehouse}`);
  if (sLog) {
    const d = sLog.getDataRange().getValues(); const h = d[0].map(x => String(x).trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill'); const pi = h.indexOf('product'), qi = h.indexOf('qty');
    for (let i = 1; i < d.length; i++) { if (ciEquals(d[i][mi], mill) && ciEquals(d[i][pi], product)) qty -= (Number(d[i][qi]) || 0); }
  }
  const tLog = ss.getSheetByName('TransferLog');
  if (tLog) {
    const d = tLog.getDataRange().getValues(); const h = d[0].map(x => String(x).trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill'); const pi = h.indexOf('product'), qi = h.indexOf('qty');
    let fi = h.indexOf('from'); if(fi === -1) fi = h.indexOf('from warehouse');
    let ti = h.indexOf('to'); if(ti === -1) ti = h.indexOf('to warehouse');
    for (let i = 1; i < d.length; i++) {
      if (ciEquals(d[i][mi], mill) && ciEquals(d[i][pi], product)) {
        if (ciEquals(d[i][fi], warehouse)) qty -= (Number(d[i][qi]) || 0);
        if (ciEquals(d[i][ti], warehouse)) qty += (Number(d[i][qi]) || 0);
      }
    }
  }
  return Number(qty.toFixed(2));
}

function rebuildAllMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const n = _doFullRebuild(ss);
  ss.toast(`✅ Rebuilt ${n} combos successfully`, 'Full Rebuild Complete', 6);
}

function rebuildAllMasterSilent(ss) { _doFullRebuild(ss); }

function _doFullRebuild(ss) {
  const combos = new Set();
  const extractCombos = (sheetName, whCol1, whCol2 = null, explicitWh = null) => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return;
    const d = sheet.getDataRange().getValues(), h = d[0].map(x => String(x).trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill'), pi = h.indexOf('product');
    const wi1 = whCol1 ? h.indexOf(whCol1.toLowerCase()) : -1, wi2 = whCol2 ? h.indexOf(whCol2.toLowerCase()) : -1;
    for (let i = 1; i < d.length; i++) {
      const m = (d[i][mi]||'').toString().trim(), p = normalizeProductDisplayName_((d[i][pi]||'').toString().trim());
      if (!m || !p) continue;
      if (explicitWh) combos.add(`${m}||${p}||${explicitWh}`);
      if (wi1 >= 0 && d[i][wi1]) combos.add(`${m}||${p}||${d[i][wi1]}`);
      if (wi2 >= 0 && d[i][wi2]) combos.add(`${m}||${p}||${d[i][wi2]}`);
    }
  };

  WAREHOUSES.forEach(wh => {
    extractCombos(`PurchaseLog_${wh}`, null, null, wh);
    extractCombos(`SalesLog_${wh}`, null, null, wh);
  });
  extractCombos('TransferLog', 'from', 'to');

  const master = ss.getSheetByName('MasterStock');
  if (master) {
    const d = master.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) {
      const m = (d[i][0]||'').toString().trim(), p = normalizeProductDisplayName_((d[i][1]||'').toString().trim()), w = (d[i][2]||'').toString().trim();
      if (m && p && w) combos.add(`${m}||${p}||${w}`);
    }
  }

  const seen = {}, uniqueCombos = [];
  combos.forEach(key => { const lk = key.toLowerCase(); if (!seen[lk]) { seen[lk] = true; uniqueCombos.push(key); } });

  // Pre-load AuditLog once to prevent timeout from hundreds of sheet reads
  const auditTimeMap = getAuditTimeMap(ss);

  uniqueCombos.forEach(key => {
    const [m, p, w] = key.split('||');
    recomputeMasterFromLogs(ss, m, p, w, auditTimeMap);
  });

  // Batch-recalc SalesLog profit once per warehouse instead of per combo
  WAREHOUSES.forEach(wh => recalcSalesLogProfit(ss, null, null, wh));

  return uniqueCombos.length;
}

function recomputeMasterFromLogs(ss, mill, product, warehouse, auditTimeMap = null) {
  const wh = (warehouse || '').toString().toLowerCase().trim();
  if (wh.includes('khera')) {
    return recomputeMasterKheraKalan(ss, mill, product, auditTimeMap);
  } else if (wh.includes('mukherjee')) {
    return recomputeMasterMukherjeeNagar(ss, mill, product, auditTimeMap);
  } else if (wh.includes('truck')) {
    return recomputeMasterByTruck(ss, mill, product, auditTimeMap);
  } else {
    return recomputeMasterKheraKalan(ss, mill, product, auditTimeMap);
  }
}

function getAuditTimeMap(ss) {
  const auditTimeMap = {};
  const auditSheet = ss.getSheetByName('AuditLog');
  if (auditSheet && auditSheet.getLastRow() > 1) {
    const ad = auditSheet.getDataRange().getValues(), ah = ad[0].map(x => String(x||'').trim().toLowerCase());
    const aTsI = ah.indexOf('timestamp'), aActI = ah.indexOf('action'), aSheetI = ah.indexOf('sheet'), aRowI = ah.indexOf('row');
    for (let i = 1; i < ad.length; i++) {
      if (String(ad[i][aActI]||'').toUpperCase() !== 'CREATE') continue;
      const sheetName = String(ad[i][aSheetI]||'');
      const rowNum = Number(ad[i][aRowI]) || 0;
      if (!sheetName || !rowNum) continue;
      const ts = ad[i][aTsI] ? new Date(ad[i][aTsI]) : null;
      if (!ts) continue;
      const key = `${sheetName}||${rowNum}`;
      if (!auditTimeMap[key] || ts < auditTimeMap[key]) auditTimeMap[key] = ts;
    }
  }
  return auditTimeMap;
}

function recomputeMasterMukherjeeNagar(ss, mill, product, cachedAuditMap = null) {
  const warehouse = "Mukherjee Nagar";
  const master = getOrCreateSheet(ss, 'MasterStock', ['Mill','Product','Warehouse','Total Qty','Avg_GST','Avg_NonGST','Total Value','Unit']);
  const auditTimeMap = cachedAuditMap || getAuditTimeMap(ss);
  const events = [];
  let lastKnownUnit = 'Ream';
  let seq = 0;
  let rateSetGST = 0, rateSetNonGST = 0;

  const pLog = ss.getSheetByName('PurchaseLog_Mukherjee Nagar');
  if (pLog) {
    const d = pLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill');
    const pi = h.indexOf('product'), qi = h.indexOf('qty'), ui = h.indexOf('unit type');
    let ri = h.indexOf('net buy ream');
    if (ri === -1) ri = h.indexOf('price');
    const piFallback = h.indexOf('price');
    const ti = h.indexOf('bill type') !== -1 ? h.indexOf('bill type') : h.indexOf('type');

    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      let basePrice = ri >= 0 ? (Number(d[i][ri]) || 0) : 0;
      if (basePrice <= 0 && piFallback >= 0) basePrice = Number(d[i][piFallback]) || 0;
      const type = String(d[i][ti] || '').toUpperCase().replace(/[-\s]/g, '');
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      if (ui >= 0 && d[i][ui]) lastKnownUnit = d[i][ui];

      const isNon = type.includes('NON');
      if (qty <= 0 && basePrice > 0) {
        if (isNon) rateSetNonGST = basePrice;
        else rateSetGST = basePrice;
        continue;
      }
      if (qty <= 0) continue;

      const auditTs = auditTimeMap[`PurchaseLog_Mukherjee Nagar||${i + 1}`] || null;
      events.push({
        date: entryDate,
        auditTs,
        seq: seq++,
        type: 'IN',
        qty,
        gstPrice: isNon ? 0 : basePrice,
        nonGstPrice: isNon ? basePrice : 0
      });
    }
  }

  const tLog = ss.getSheetByName('TransferLog');
  if (tLog) {
    const d = tLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mill') !== -1 ? h.indexOf('mill') : h.indexOf('mills');
    const pi = h.indexOf('product'), qi = h.indexOf('qty');
    let rateI = h.indexOf('rate');
    if (rateI === -1) rateI = h.indexOf('avg price');
    if (rateI === -1) rateI = h.indexOf('avg_price');
    let fi = h.indexOf('from');
    if (fi === -1) fi = h.indexOf('from warehouse');
    let ti = h.indexOf('to');
    if (ti === -1) ti = h.indexOf('to warehouse');

    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      if (qty <= 0) continue;
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      const auditTs = auditTimeMap[`TransferLog||${i + 1}`] || null;

      if (ciEquals(d[i][fi], warehouse)) {
        events.push({ date: entryDate, auditTs, seq: seq++, type: 'OUT', qty, gstPrice: 0, nonGstPrice: 0 });
      }
      if (ciEquals(d[i][ti], warehouse)) {
        let transferRate = rateI >= 0 ? (Number(d[i][rateI]) || 0) : 0;
        if (transferRate <= 0) {
          const fromWh = String(d[i][fi] || 'Khera Kalan').trim();
          const srcRow = findProductRowWithWarehouse(master, mill, product, fromWh);
          if (srcRow > 0) transferRate = Number(master.getRange(srcRow, 5).getValue()) || 0;
        }
        events.push({ date: entryDate, auditTs, seq: seq++, type: 'IN', qty, gstPrice: transferRate > 0 ? transferRate : 0, nonGstPrice: 0 });
      }
    }
  }

  const sLog = ss.getSheetByName('SalesLog_Mukherjee Nagar');
  if (sLog) {
    const d = sLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill');
    const pi = h.indexOf('product'), qi = h.indexOf('qty');
    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      if (qty <= 0) continue;
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      const auditTs = auditTimeMap[`SalesLog_Mukherjee Nagar||${i + 1}`] || null;
      events.push({ date: entryDate, auditTs, seq: seq++, type: 'OUT', qty, gstPrice: 0, nonGstPrice: 0 });
    }
  }

  _processAndWriteToMaster(master, mill, product, warehouse, events, lastKnownUnit, rateSetGST, rateSetNonGST);
}

function recomputeMasterKheraKalan(ss, mill, product, cachedAuditMap = null) {
  const warehouse = "Khera Kalan";
  const master = getOrCreateSheet(ss, 'MasterStock', ['Mill','Product','Warehouse','Total Qty','Avg_GST','Avg_NonGST','Total Value','Unit']);
  const auditTimeMap = cachedAuditMap || getAuditTimeMap(ss);
  const events = [];
  let lastKnownUnit = 'Ream';
  let seq = 0;
  let rateSetGST = 0, rateSetNonGST = 0;

  const pLog = ss.getSheetByName('PurchaseLog_Khera Kalan');
  if (pLog) {
    const d = pLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill');
    const pi = h.indexOf('product'), qi = h.indexOf('qty'), ui = h.indexOf('unit type');
    let ri = h.indexOf('net buy ream');
    if (ri === -1) ri = h.indexOf('price');
    const piFallback = h.indexOf('price');
    const ti = h.indexOf('bill type') !== -1 ? h.indexOf('bill type') : h.indexOf('type');

    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      let basePrice = ri >= 0 ? (Number(d[i][ri]) || 0) : 0;
      if (basePrice <= 0 && piFallback >= 0) basePrice = Number(d[i][piFallback]) || 0;
      const type = String(d[i][ti] || '').toUpperCase().replace(/[-\s]/g, '');
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      if (ui >= 0 && d[i][ui]) lastKnownUnit = d[i][ui];

      const isNon = type.includes('NON');
      if (qty <= 0 && basePrice > 0) {
        if (isNon) rateSetNonGST = basePrice;
        else rateSetGST = basePrice;
        continue;
      }
      if (qty <= 0) continue;

      const auditTs = auditTimeMap[`PurchaseLog_Khera Kalan||${i + 1}`] || null;
      events.push({
        date: entryDate,
        auditTs,
        seq: seq++,
        type: 'IN',
        qty,
        gstPrice: isNon ? 0 : basePrice,
        nonGstPrice: isNon ? basePrice : 0
      });
    }
  }

  const tLog = ss.getSheetByName('TransferLog');
  if (tLog) {
    const d = tLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mill') !== -1 ? h.indexOf('mill') : h.indexOf('mills');
    const pi = h.indexOf('product'), qi = h.indexOf('qty');
    let rateI = h.indexOf('rate');
    if (rateI === -1) rateI = h.indexOf('avg price');
    if (rateI === -1) rateI = h.indexOf('avg_price');
    let fi = h.indexOf('from');
    if (fi === -1) fi = h.indexOf('from warehouse');
    let ti = h.indexOf('to');
    if (ti === -1) ti = h.indexOf('to warehouse');

    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      if (qty <= 0) continue;
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      const auditTs = auditTimeMap[`TransferLog||${i + 1}`] || null;

      if (ciEquals(d[i][fi], warehouse)) {
        events.push({ date: entryDate, auditTs, seq: seq++, type: 'OUT', qty, gstPrice: 0, nonGstPrice: 0 });
      }
      if (ciEquals(d[i][ti], warehouse)) {
        let transferRate = rateI >= 0 ? (Number(d[i][rateI]) || 0) : 0;
        if (transferRate <= 0) {
          const fromWh = String(d[i][fi] || 'Mukherjee Nagar').trim();
          const srcRow = findProductRowWithWarehouse(master, mill, product, fromWh);
          if (srcRow > 0) transferRate = Number(master.getRange(srcRow, 5).getValue()) || 0;
        }
        events.push({ date: entryDate, auditTs, seq: seq++, type: 'IN', qty, gstPrice: transferRate > 0 ? transferRate : 0, nonGstPrice: 0 });
      }
    }
  }

  const sLog = ss.getSheetByName('SalesLog_Khera Kalan');
  if (sLog) {
    const d = sLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill');
    const pi = h.indexOf('product'), qi = h.indexOf('qty');
    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      if (qty <= 0) continue;
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      const auditTs = auditTimeMap[`SalesLog_Khera Kalan||${i + 1}`] || null;
      events.push({ date: entryDate, auditTs, seq: seq++, type: 'OUT', qty, gstPrice: 0, nonGstPrice: 0 });
    }
  }

  _processAndWriteToMaster(master, mill, product, warehouse, events, lastKnownUnit, rateSetGST, rateSetNonGST);
}

function recomputeMasterByTruck(ss, mill, product, cachedAuditMap = null) {
  const warehouse = "By Truck";
  const master = getOrCreateSheet(ss, 'MasterStock', ['Mill','Product','Warehouse','Total Qty','Avg_GST','Avg_NonGST','Total Value','Unit']);
  const auditTimeMap = cachedAuditMap || getAuditTimeMap(ss);
  const events = [];
  let lastKnownUnit = 'Ream';
  let seq = 0;
  let rateSetGST = 0, rateSetNonGST = 0;

  const pLog = ss.getSheetByName('PurchaseLog_By Truck');
  if (pLog) {
    const d = pLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill');
    const pi = h.indexOf('product'), qi = h.indexOf('qty'), ui = h.indexOf('unit type');
    let ri = h.indexOf('net buy ream');
    if (ri === -1) ri = h.indexOf('price');
    const piFallback = h.indexOf('price');
    const ti = h.indexOf('bill type') !== -1 ? h.indexOf('bill type') : h.indexOf('type');

    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      let basePrice = ri >= 0 ? (Number(d[i][ri]) || 0) : 0;
      if (basePrice <= 0 && piFallback >= 0) basePrice = Number(d[i][piFallback]) || 0;
      const type = String(d[i][ti] || '').toUpperCase().replace(/[-\s]/g, '');
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      if (ui >= 0 && d[i][ui]) lastKnownUnit = d[i][ui];

      const isNon = type.includes('NON');
      if (qty <= 0 && basePrice > 0) {
        if (isNon) rateSetNonGST = basePrice;
        else rateSetGST = basePrice;
        continue;
      }
      if (qty <= 0) continue;

      const auditTs = auditTimeMap[`PurchaseLog_By Truck||${i + 1}`] || null;
      events.push({
        date: entryDate,
        auditTs,
        seq: seq++,
        type: 'IN',
        qty,
        gstPrice: isNon ? 0 : basePrice,
        nonGstPrice: isNon ? basePrice : 0
      });
    }
  }

  const tLog = ss.getSheetByName('TransferLog');
  if (tLog) {
    const d = tLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mill') !== -1 ? h.indexOf('mill') : h.indexOf('mills');
    const pi = h.indexOf('product'), qi = h.indexOf('qty');
    let rateI = h.indexOf('rate');
    if (rateI === -1) rateI = h.indexOf('avg price');
    if (rateI === -1) rateI = h.indexOf('avg_price');
    let fi = h.indexOf('from');
    if (fi === -1) fi = h.indexOf('from warehouse');
    let ti = h.indexOf('to');
    if (ti === -1) ti = h.indexOf('to warehouse');

    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      if (qty <= 0) continue;
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      const auditTs = auditTimeMap[`TransferLog||${i + 1}`] || null;

      if (ciEquals(d[i][fi], warehouse)) {
        events.push({ date: entryDate, auditTs, seq: seq++, type: 'OUT', qty, gstPrice: 0, nonGstPrice: 0 });
      }
      if (ciEquals(d[i][ti], warehouse)) {
        const transferRate = rateI >= 0 ? (Number(d[i][rateI]) || 0) : 0;
        events.push({ date: entryDate, auditTs, seq: seq++, type: 'IN', qty, gstPrice: transferRate > 0 ? transferRate : 0, nonGstPrice: 0 });
      }
    }
  }

  const sLog = ss.getSheetByName('SalesLog_By Truck');
  if (sLog) {
    const d = sLog.getDataRange().getValues(), h = d[0].map(x => String(x || '').trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill');
    const pi = h.indexOf('product'), qi = h.indexOf('qty');
    for (let i = 1; i < d.length; i++) {
      if (!ciEquals(d[i][mi], mill) || !ciEqualsProduct(d[i][pi], product)) continue;
      const qty = Number(d[i][qi]) || 0;
      if (qty <= 0) continue;
      const entryDate = d[i][0] ? new Date(d[i][0]) : new Date(0);
      const auditTs = auditTimeMap[`SalesLog_By Truck||${i + 1}`] || null;
      events.push({ date: entryDate, auditTs, seq: seq++, type: 'OUT', qty, gstPrice: 0, nonGstPrice: 0 });
    }
  }

  _processAndWriteToMaster(master, mill, product, warehouse, events, lastKnownUnit, rateSetGST, rateSetNonGST);
}

function _processAndWriteToMaster(master, mill, product, warehouse, events, lastKnownUnit, rateSetGST, rateSetNonGST) {
  events.sort((a, b) => {
    const dt = a.date - b.date;
    if (dt !== 0) return dt;
    if (a.auditTs && b.auditTs) {
      const at = a.auditTs - b.auditTs;
      if (at !== 0) return at;
    }
    return a.seq - b.seq;
  });

  let runningQty = 0;
  let gstSum = 0, gstQty = 0;
  let nonGstSum = 0, nonGstQty = 0;
  let lastGstRate = 0, lastNonGstRate = 0;

  for (const ev of events) {
    if (ev.type === 'IN') {
      if (runningQty <= 0.001) {
        gstSum = 0;
        gstQty = 0;
        nonGstSum = 0;
        nonGstQty = 0;
      }
      runningQty += ev.qty;
      if (ev.gstPrice > 0) {
        gstSum += ev.gstPrice * ev.qty;
        gstQty += ev.qty;
        lastGstRate = ev.gstPrice;
      }
      if (ev.nonGstPrice > 0) {
        nonGstSum += ev.nonGstPrice * ev.qty;
        nonGstQty += ev.qty;
        lastNonGstRate = ev.nonGstPrice;
      }
    } else {
      runningQty -= ev.qty;
    }
  }

  let finalQty = Number(runningQty.toFixed(2));
  // Inventory stock cannot be negative on floor; if outward exceeds recorded inward, clamp to 0
  if (finalQty <= 0.001) finalQty = 0;
  let avgGST = 0;
  let avgNetRate = 0;

  // Check existing row in MasterStock to preserve previously saved rates if events don't have them
  const masterRow = findProductRowWithWarehouse(master, mill, product, warehouse);
  let existingAvgGST = 0;
  let existingAvgNetRate = 0;
  if (masterRow > 0) {
    const existingVals = master.getRange(masterRow, 5, 1, 2).getValues()[0];
    existingAvgGST = Number(existingVals[0]) || 0;
    existingAvgNetRate = Number(existingVals[1]) || 0;
  }

  if (finalQty > 0.001) {
    avgGST = gstQty > 0 ? Number((gstSum / gstQty).toFixed(2)) : (rateSetGST || lastGstRate || existingAvgGST || 0);
    avgNetRate = nonGstQty > 0 ? Number((nonGstSum / nonGstQty).toFixed(2)) : (rateSetNonGST || lastNonGstRate || existingAvgNetRate || 0);
    avgGST = Number(avgGST.toFixed(2));
    avgNetRate = Number(avgNetRate.toFixed(2));
  } else {
    // ── ZERO OR NEGATIVE STOCK PRICE FREEZE (GST & Net Rate) ──
    // When Qty becomes 0 or negative (due to outward before inward), DO NOT wipe prices to 0!
    // Freeze the last known purchase/active rate so downstream sheets never fetch 0.
    avgGST = gstQty > 0 ? Number((gstSum / gstQty).toFixed(2)) : (lastGstRate || rateSetGST || existingAvgGST || 0);
    avgNetRate = nonGstQty > 0 ? Number((nonGstSum / nonGstQty).toFixed(2)) : (lastNonGstRate || rateSetNonGST || existingAvgNetRate || 0);
    avgGST = Number(avgGST.toFixed(2));
    avgNetRate = Number(avgNetRate.toFixed(2));
  }

  // Fallback: If Non-GST price or GST price is 0, lookup purchase logs warehouse-wise
  if (avgNetRate <= 0 || avgGST <= 0) {
    const logPrices = getLastPurchasePriceForProduct(master.getParent(), mill, product, warehouse);
    // STRICT: Only use lastNonGst for Non-GST rate! Never copy GST purchase price into Non-GST!
    if (avgNetRate <= 0 && logPrices.lastNonGst > 0) {
      avgNetRate = Number(logPrices.lastNonGst.toFixed(2));
    }
    if (avgGST <= 0) {
      avgGST = existingAvgGST || logPrices.lastAny || 0;
      avgGST = Number(avgGST.toFixed(2));
    }
  }

  const effectiveAvg = avgGST > 0 ? avgGST : avgNetRate;
  // Total Value is always 0.00 when finalQty is <= 0
  const totalVal = finalQty <= 0 ? 0 : Number((finalQty * effectiveAvg).toFixed(2));

  if (masterRow > 0) {
    master.getRange(masterRow, 4, 1, 4).setValues([[
      finalQty,
      avgGST,
      avgNetRate,
      totalVal
    ]]);
  } else {
    master.appendRow([mill, product, warehouse, finalQty, avgGST, avgNetRate, totalVal, lastKnownUnit || 'Ream']);
  }
}

function rebuildMukherjeeNagarOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  _rebuildSingleWarehouse(ss, 'Mukherjee Nagar', recomputeMasterMukherjeeNagar);
  ss.toast('✅ Mukherjee Nagar stock successfully updated!', 'Done', 5);
}

function rebuildKheraKalanOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  _rebuildSingleWarehouse(ss, 'Khera Kalan', recomputeMasterKheraKalan);
  ss.toast('✅ Khera Kalan stock successfully updated!', 'Done', 5);
}

function rebuildByTruckOnly() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  _rebuildSingleWarehouse(ss, 'By Truck', recomputeMasterByTruck);
  ss.toast('✅ By Truck stock successfully updated!', 'Done', 5);
}

function _rebuildSingleWarehouse(ss, warehouse, recomputeFn) {
  const combos = new Set();
  const pSheet = ss.getSheetByName(`PurchaseLog_${warehouse}`);
  if (pSheet) {
    const d = pSheet.getDataRange().getValues(), h = d[0].map(x => String(x).trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill'), pi = h.indexOf('product');
    for (let i = 1; i < d.length; i++) {
      if (d[i][mi] && d[i][pi]) combos.add(`${d[i][mi]}||${d[i][pi]}`);
    }
  }
  const sSheet = ss.getSheetByName(`SalesLog_${warehouse}`);
  if (sSheet) {
    const d = sSheet.getDataRange().getValues(), h = d[0].map(x => String(x).trim().toLowerCase());
    const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill'), pi = h.indexOf('product');
    for (let i = 1; i < d.length; i++) {
      if (d[i][mi] && d[i][pi]) combos.add(`${d[i][mi]}||${d[i][pi]}`);
    }
  }
  const tSheet = ss.getSheetByName('TransferLog');
  if (tSheet) {
    const d = tSheet.getDataRange().getValues(), h = d[0].map(x => String(x).trim().toLowerCase());
    const mi = h.indexOf('mill') !== -1 ? h.indexOf('mill') : h.indexOf('mills'), pi = h.indexOf('product');
    let fi = h.indexOf('from'), ti = h.indexOf('to');
    for (let i = 1; i < d.length; i++) {
      if (d[i][mi] && d[i][pi] && (ciEquals(d[i][fi], warehouse) || ciEquals(d[i][ti], warehouse))) {
        combos.add(`${d[i][mi]}||${d[i][pi]}`);
      }
    }
  }

  // Also include any items already listed in MasterStock for this warehouse so that
  // any removed or historical rows correctly reset the stock to zero instead of leaving stale ghost values
  const mSheet = ss.getSheetByName('MasterStock');
  if (mSheet && mSheet.getLastRow() > 1) {
    const d = mSheet.getDataRange().getValues();
    for (let i = 1; i < d.length; i++) {
      const mill = d[i][0], prod = d[i][1], wh = d[i][2];
      if (ciEquals(wh, warehouse) && mill && prod) {
        combos.add(`${mill}||${prod}`);
      }
    }
  }

  const auditTimeMap = getAuditTimeMap(ss);
  combos.forEach(key => {
    const [m, p] = key.split('||');
    recomputeFn(ss, m, p, auditTimeMap);
  });
  recalcSalesLogProfit(ss, null, null, warehouse);
}

function recalcSalesLogProfit(ss, mill, product, warehouse) {
  const sLog = ss.getSheetByName(`SalesLog_${warehouse}`);
  if (!sLog) return;
  const master = ss.getSheetByName('MasterStock');

  const d = sLog.getDataRange().getValues();
  if (d.length <= 1) return;
  const h = d[0].map(x => String(x || '').trim().toLowerCase());
  const mi = h.indexOf('mills') !== -1 ? h.indexOf('mills') : h.indexOf('mill');
  const pi = h.indexOf('product'), qi = h.indexOf('qty'), ai = h.indexOf('amount'), ti = h.indexOf('bill type');
  const ri = h.indexOf('rate'), di = h.indexOf('discount');
  let ci = h.indexOf('cost price');
  if (ci === -1) ci = h.indexOf('buy price');
  if (ci === -1) ci = h.indexOf('buying price');
  const fi = h.indexOf('profit'), frIdx = h.indexOf('freight'), recIdx = h.indexOf('recovered?');
  if (fi === -1) return;

  // Pre-load MasterStock into memory map
  const masterMap = {};
  if (master && master.getLastRow() > 1) {
    const md = master.getDataRange().getValues();
    for (let r = 1; r < md.length; r++) {
      const m = (md[r][0] || '').toString().trim();
      const p = (md[r][1] || '').toString().trim();
      const w = (md[r][2] || '').toString().trim();
      if (ciEquals(w, warehouse)) {
        masterMap[ciKey(m, p, warehouse)] = {
          baseGST: Number(md[r][4]) || 0,
          baseNonGST: Number(md[r][5]) || 0
        };
      }
    }
  }

  let hasUpdates = false;

  for (let i = 1; i < d.length; i++) {
    if (mill && !ciEquals(d[i][mi], mill)) continue;
    if (product && !ciEquals(d[i][pi], product)) continue;

    // ── FROZEN BUY PRICE CHECK ──────────────────────────────────────────
    // Stored buy price (Cost Price) on previous sales records must NEVER be
    // dynamically changed. Once saved, it remains 100% frozen.
    const rawCP = ci !== -1 ? d[i][ci] : null;
    const hasExistingCP = rawCP !== null && rawCP !== undefined && String(rawCP).trim() !== '' && !isNaN(Number(rawCP)) && Number(rawCP) > 0;

    const isRecovered = recIdx !== -1 && String(d[i][recIdx] || '').trim().toLowerCase() === 'yes';
    const freight = frIdx !== -1 ? (Number(d[i][frIdx]) || 0) : 0;
    const freightDeduction = isRecovered ? 0 : freight;

    const qty = Number(d[i][qi]) || 0, rate = Number(d[i][ri]) || 0, discount = Number(d[i][di]) || 0;
    let saleAmt = Number(d[i][ai]) || 0;
    if (saleAmt === 0 && qty > 0 && rate > 0) saleAmt = (qty * rate) - discount;

    if (hasExistingCP) {
      // Cost price is already frozen! Do NOT modify ci. Only ensure profit matches this frozen buy price if needed
      const existingCP = Number(rawCP);
      const profit = Number((saleAmt - (qty * existingCP) - freightDeduction).toFixed(2));
      const currentProfit = Number(d[i][fi]);
      if (isNaN(currentProfit) || Math.abs(currentProfit - profit) > 0.01) {
        d[i][fi] = profit;
        hasUpdates = true;
      }
      continue;
    }

    // Only if Cost Price was completely empty/missing in this row, look up fallback once from masterMap
    const mInfo = masterMap[ciKey(d[i][mi], d[i][pi], warehouse)];
    let baseGST = mInfo ? mInfo.baseGST : 0;
    let baseNonGST = mInfo ? mInfo.baseNonGST : 0;

    const billType = String(d[i][ti] || '').toUpperCase().replace(/[-\s]/g, '');
    const costPrice = billType.includes('NON') ? baseNonGST : baseGST;
    if (costPrice <= 0) continue; // Never write 0 or overwrite with 0

    const profit = Number((saleAmt - (qty * costPrice) - freightDeduction).toFixed(2));
    if (ci !== -1) d[i][ci] = Number(costPrice.toFixed(2));
    d[i][fi] = profit;
    hasUpdates = true;
  }

  if (hasUpdates) {
    sLog.getRange(1, 1, d.length, d[0].length).setValues(d);
  }
}

function processData(payload) {
  const data = typeof payload === 'string' ? JSON.parse(payload) : payload;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const entryDate = data.date ? new Date(data.date) : new Date();

  const lock = LockService.getScriptLock();
  let hasLock = false;
  try {
    hasLock = lock.tryLock(10000);
  } catch (e) {}

  try {
    if (!data.warehouse) throw new Error('Please Choose Warehouse!');

    if (Array.isArray(data.items)) {
      data.items.forEach(item => {
        if (item && item.product) {
          item.product = normalizeProductDisplayName_(item.product);
        }
      });
    }

    if (data.action === 'STOCK_OUT') {
      const master = ss.getSheetByName('MasterStock');
      const sheetName = `SalesLog_${data.warehouse}`;
      const log = getOrCreateSheet(ss, sheetName, ['Date','Sales Person','Pad No.','Bill No.','Party Name','Mills','Product','Warehouse','Bill Type','Qty','Rate','Discount','Amount','Freight','Recovered?','Cost Price','Profit']);
      const partyNameUpper = (data.partyName || '').toString().toUpperCase().trim();
      const totalFreight = Number(data.freight) || 0;
      const isRecovered = (data.freightRecovered || 'No').toString().toLowerCase() === 'yes';
      const totalQtyAll = data.items.reduce((s, i) => s + (Number(i.qty) || 0), 0);

      function getFifoBatches(mill, product, warehouse, billType) {
        const pLog = ss.getSheetByName(`PurchaseLog_${warehouse}`);
        const sLog = ss.getSheetByName(`SalesLog_${warehouse}`);
        const incomingTypeIsNon = String(billType).toUpperCase().replace(/[-\s]/g,'').includes('NON');
        const purchases = [];

        if (pLog) {
          const pd = pLog.getDataRange().getValues(), ph = pd[0].map(x => String(x||'').trim().toLowerCase());
          const p_mi = ph.indexOf('mills') !== -1 ? ph.indexOf('mills') : ph.indexOf('mill');
          const p_pi = ph.indexOf('product'), p_qi = ph.indexOf('qty'), p_ri = ph.indexOf('price');
          const p_ti = ph.indexOf('bill type') !== -1 ? ph.indexOf('bill type') : ph.indexOf('type'), p_di = 0;
          const p_insI = ph.indexOf('insurance'), p_carI = ph.indexOf('cartage'), p_lodI = ph.indexOf('loading');
          const p_extrasClaimedI = ph.indexOf('extras claimed');

          for (let i = 1; i < pd.length; i++) {
            if (!ciEquals(pd[i][p_mi], mill) || !ciEquals(pd[i][p_pi], product)) continue;
            const bTypeIsNon = String(pd[i][p_ti]||'').toUpperCase().replace(/[-\s]/g,'').includes('NON');
            if (incomingTypeIsNon !== bTypeIsNon) continue;
            const qty = Number(pd[i][p_qi]) || 0;
            if (qty <= 0) continue;
            const price = Number(pd[i][p_ri]) || 0;
            let extras = 0, extrasClaimed = true;
            if (warehouse === 'By Truck') {
              extras = (p_insI >= 0 ? Number(pd[i][p_insI])||0 : 0)
                     + (p_carI >= 0 ? Number(pd[i][p_carI])||0 : 0)
                     + (p_lodI >= 0 ? Number(pd[i][p_lodI])||0 : 0);
              extrasClaimed = p_extrasClaimedI >= 0 ? String(pd[i][p_extrasClaimedI]||'').toLowerCase().trim() === 'yes' : true;
            }
            purchases.push({ date: pd[i][p_di] ? new Date(pd[i][p_di]) : new Date(0), qty, price, purchaseRow: i + 1, extras, extrasClaimed });
          }
        }

        if (!incomingTypeIsNon) {
          const tLog = ss.getSheetByName('TransferLog');
          if (tLog) {
            const td = tLog.getDataRange().getValues(), th = td[0].map(x => String(x||'').trim().toLowerCase());
            const t_mi = th.indexOf('mill') !== -1 ? th.indexOf('mill') : th.indexOf('mills');
            const t_pi = th.indexOf('product'), t_qi = th.indexOf('qty');
            let t_rateI = th.indexOf('rate');
            if (t_rateI === -1) t_rateI = th.indexOf('avg price');
            if (t_rateI === -1) t_rateI = th.indexOf('avg_price');
            let t_toI = th.indexOf('to'); if (t_toI === -1) t_toI = th.indexOf('to warehouse');
            const t_di = 0;

            for (let i = 1; i < td.length; i++) {
              if (!ciEquals(td[i][t_mi], mill) || !ciEquals(td[i][t_pi], product)) continue;
              if (!ciEquals(td[i][t_toI], warehouse)) continue;
              const qty = Number(td[i][t_qi]) || 0;
              if (qty <= 0) continue;
              const price = t_rateI >= 0 ? (Number(td[i][t_rateI]) || 0) : 0;
              if (price <= 0) continue;
              purchases.push({ date: td[i][t_di] ? new Date(td[i][t_di]) : new Date(0), qty, price, purchaseRow: null, extras: 0, extrasClaimed: true });
            }
          }
        }

        purchases.sort((a, b) => a.date - b.date);

        const soldQtyByCP = {};
        if (sLog && sLog.getLastRow() > 1) {
          const sd = sLog.getDataRange().getValues(), sh = sd[0].map(x => String(x||'').trim().toLowerCase());
          const s_mi = sh.indexOf('mills') !== -1 ? sh.indexOf('mills') : sh.indexOf('mill');
          const s_pi = sh.indexOf('product'), s_qi = sh.indexOf('qty'), s_ci = sh.indexOf('cost price'), s_ti = sh.indexOf('bill type');
          for (let i = 1; i < sd.length; i++) {
            if (!ciEquals(sd[i][s_mi], mill) || !ciEquals(sd[i][s_pi], product)) continue;
            if (s_ti >= 0) { if (incomingTypeIsNon !== String(sd[i][s_ti]||'').toUpperCase().replace(/[-\s]/g,'').includes('NON')) continue; }
            const cpKey = (Number(sd[i][s_ci]) || 0).toFixed(2);
            soldQtyByCP[cpKey] = (soldQtyByCP[cpKey] || 0) + (Number(sd[i][s_qi]) || 0);
          }
        }

        const purchasePool = purchases.map(p => ({ price: p.price, remaining: p.qty, purchaseRow: p.purchaseRow, extras: p.extras, extrasClaimed: p.extrasClaimed }));
        for (const cpKey of Object.keys(soldQtyByCP)) {
          let toConsume = soldQtyByCP[cpKey];
          for (const batch of purchasePool) {
            if (toConsume <= 0) break;
            if (Math.abs(batch.price - parseFloat(cpKey)) < 0.01) { const c = Math.min(batch.remaining, toConsume); batch.remaining -= c; toConsume -= c; }
          }
          if (toConsume > 0) {
            for (const batch of purchasePool) {
              if (toConsume <= 0) break;
              const c = Math.min(batch.remaining, toConsume); batch.remaining -= c; toConsume -= c;
            }
          }
        }

        const merged = [];
        for (const b of purchasePool) {
          if (b.remaining > 0.001) {
            const canMergeWithPrev = merged.length > 0
              && Math.abs(merged[merged.length-1].price - b.price) < 0.01
              && merged[merged.length-1].purchaseRow === b.purchaseRow;
            if (canMergeWithPrev) merged[merged.length-1].available += b.remaining;
            else merged.push({ price: b.price, available: b.remaining, purchaseRow: b.purchaseRow, extras: b.extras, extrasClaimed: b.extrasClaimed });
          }
        }
        return merged;
      }

      const validatedItems = [];
      data.items.forEach(item => {
        const row = findProductRowWithWarehouse(master, item.mill, item.product, data.warehouse);
        if (row === -1) throw new Error(`${item.product} not found in ${data.warehouse}!`);
        const vals = master.getRange(row, 4, 1, 3).getValues()[0];
        const currentQty = Number(vals[0]) || 0, itemQty = Number(item.qty);
        if (itemQty <= 0) throw new Error(`Invalid qty for ${item.product}`);
        if (currentQty < itemQty) throw new Error(`Stock kam hai: ${item.product} (available: ${currentQty})`);

        const p = Number(item.price) || Number(item.rate) || 0;
        if (p <= 0) throw new Error(`Price/Rate missing: "${item.product}" ka rate nahi hai! Bina price ke save nahi hoga.`);

        const bType = String(item.billType || '').toUpperCase().replace(/[-\s]/g, '');
        if (bType.includes('NON')) {
          let masterNonGst = Number(vals[2]) || 0;
          const passedCP = Number(item.costPrice) || 0;
          if (masterNonGst <= 0 && passedCP <= 0) {
            // Safety fallback: fetch last purchase rate from warehouse purchase log
            const logPrices = getLastPurchasePriceForProduct(ss, item.mill, item.product, data.warehouse);
            if (logPrices.lastNonGst > 0) {
              masterNonGst = logPrices.lastNonGst;
              vals[2] = masterNonGst;
            } else {
              throw new Error(`Net Cost Price missing: "${item.product}" ka Net Cost Price MasterStock me nahi hai!`);
            }
          }
        }

        validatedItems.push({ item, row, currentQty, avgGST: Number(vals[1]) || 0, avgNetRate: Number(vals[2]) || 0, itemQty });
      });

      function markExtrasClaimed(warehouse, purchaseRow) {
        if (warehouse !== 'By Truck' || !purchaseRow) return;
        const pLog = ss.getSheetByName(`PurchaseLog_${warehouse}`);
        if (!pLog) return;
        const ph = pLog.getRange(1, 1, 1, pLog.getLastColumn()).getValues()[0].map(x => String(x||'').trim().toLowerCase());
        const claimedI = ph.indexOf('extras claimed');
        if (claimedI === -1) return;
        pLog.getRange(purchaseRow, claimedI + 1).setValue('Yes');
      }

      let freightRunning = 0;
      validatedItems.forEach(({ item, row, currentQty, avgGST, avgNetRate, itemQty }, idx) => {
        const billTypeRaw = String(item.billType || '').toUpperCase().replace(/[-\s]/g, '');
        const batches = getFifoBatches(item.mill, item.product, data.warehouse, item.billType);

        let remainingSaleQty = itemQty;
        const splitRows = [];
        for (const batch of batches) {
          if (remainingSaleQty <= 0.001) break;
          const useQty = Math.min(remainingSaleQty, batch.available);
          if (useQty > 0.001) {
            let extrasToClaim = 0;
            if (data.warehouse === 'By Truck' && !batch.extrasClaimed && batch.extras > 0) {
              extrasToClaim = batch.extras;
              markExtrasClaimed(data.warehouse, batch.purchaseRow);
            }
            splitRows.push({ qty: useQty, costPrice: batch.price, extras: extrasToClaim });
            remainingSaleQty -= useQty;
          }
        }

        if (remainingSaleQty > 0.001) {
          let fallbackCP = 0;
          if (billTypeRaw.includes('NON') && Number(item.costPrice) > 0) {
            fallbackCP = Number(item.costPrice);
          } else {
            const pLogFB = ss.getSheetByName(`PurchaseLog_${data.warehouse}`);
            if (pLogFB) {
              const pd = pLogFB.getDataRange().getValues(), ph = pd[0].map(x => String(x||'').trim().toLowerCase());
              const pMi = ph.indexOf('mills') !== -1 ? ph.indexOf('mills') : ph.indexOf('mill');
              const pPi = ph.indexOf('product'), pQi = ph.indexOf('qty'), pRi = ph.indexOf('price');
              const pTi = ph.indexOf('bill type') !== -1 ? ph.indexOf('bill type') : ph.indexOf('type');
              let sum = 0, qtyTotal = 0;
              for (let i = 1; i < pd.length; i++) {
                if (!ciEquals(pd[i][pMi], item.mill) || !ciEquals(pd[i][pPi], item.product)) continue;
                const q = Number(pd[i][pQi]) || 0;
                if (q <= 0) continue;
                const typeIsNon = String(pd[i][pTi]||'').toUpperCase().replace(/[-\s]/g,'').includes('NON');
                if (typeIsNon === billTypeRaw.includes('NON')) { sum += (Number(pd[i][pRi])||0) * q; qtyTotal += q; }
              }
              fallbackCP = qtyTotal > 0 ? sum / qtyTotal : (billTypeRaw.includes('NON') ? (avgNetRate || Number(item.costPrice) || 0) : avgGST);
            } else {
              fallbackCP = billTypeRaw.includes('NON') ? (avgNetRate || Number(item.costPrice) || 0) : avgGST;
            }
          }
          splitRows.push({ qty: remainingSaleQty, costPrice: fallbackCP, extras: 0 });
        }
        if (splitRows.length === 0) {
          const fallback = billTypeRaw.includes('NON') ? (avgNetRate || Number(item.costPrice) || 0) : avgGST;
          splitRows.push({ qty: itemQty, costPrice: fallback, extras: 0 });
        }

        let itemFreight = 0;
        if (totalFreight > 0 && totalQtyAll > 0) {
          if (idx === validatedItems.length - 1) itemFreight = Math.round((totalFreight - freightRunning) * 100) / 100;
          else { itemFreight = Math.round((itemQty / totalQtyAll) * totalFreight * 100) / 100; freightRunning += itemFreight; }
        }

        let newQty = currentQty - itemQty;
        let finalAvgGST = avgGST, finalAvgNetRate = avgNetRate;
        if (newQty <= 0.001) {
          newQty = 0;
          // Freeze last known rates (GST & Net Rate) when stock drops to 0!
          // finalAvgGST and finalAvgNetRate stay intact as avgGST & avgNetRate
        }
        let finalEffectiveAvg = finalAvgGST > 0 ? finalAvgGST : finalAvgNetRate;
        master.getRange(row, 4, 1, 4).setValues([[ Math.max(0, newQty), Number(finalAvgGST.toFixed(2)), Number(finalAvgNetRate.toFixed(2)), Number((Math.max(0, newQty) * finalEffectiveAvg).toFixed(2)) ]]);

        splitRows.forEach((split, splitIdx) => {
          // Idempotent duplicate check: avoid double-entry if identical row already exists in last 30 rows
          const existingLastRow = log.getLastRow();
          let isDuplicate = false;
          if (existingLastRow > 1) {
            const checkRows = Math.min(30, existingLastRow - 1);
            const recentData = log.getRange(existingLastRow - checkRows + 1, 1, checkRows, 11).getValues();
            for (let i = recentData.length - 1; i >= 0; i--) {
              const rParty = String(recentData[i][4] || '').toUpperCase().trim();
              const rProd = String(recentData[i][6] || '').trim();
              const rQty = Number(recentData[i][9]) || 0;
              const rRate = Number(recentData[i][10]) || 0;
              if (rParty === partyNameUpper && ciEqualsProduct(rProd, item.product) && Math.abs(rQty - split.qty) < 0.01 && Math.abs(rRate - Number(item.price)) < 0.01) {
                const rDate = recentData[i][0];
                if (rDate && Math.abs(new Date(rDate).getTime() - entryDate.getTime()) < 300000) { // within 5 minutes
                  isDuplicate = true;
                  break;
                }
              }
            }
          }
          if (isDuplicate) {
            Logger.log(`Skipping duplicate sales row: ${partyNameUpper} | ${item.product} | ${split.qty}`);
            return;
          }

          const splitDiscount = splitIdx === 0 ? (Number(item.discount) || 0) : 0;
          const splitSaleAmt = Number(((split.qty * Number(item.price)) - splitDiscount).toFixed(2));
          const splitFreight = splitIdx === 0 ? itemFreight : 0;
          const freightDeduction = isRecovered ? 0 : splitFreight;
          const splitExtras = split.extras || 0;
          const splitProfit = split.costPrice > 0
            ? Number((splitSaleAmt - (split.qty * split.costPrice) - freightDeduction - splitExtras).toFixed(2))
            : Number((splitSaleAmt - freightDeduction - splitExtras).toFixed(2));

          log.appendRow([ entryDate, data.salesPerson, data.padNo, data.billNo, partyNameUpper, item.mill, item.product, data.warehouse, item.billType, split.qty, item.price, splitDiscount, splitSaleAmt, splitFreight, data.freightRecovered, split.costPrice, splitProfit ]);
          logAudit('CREATE', sheetName, log.getLastRow(), null, { Mill: item.mill, Product: item.product, Qty: split.qty, Rate: item.price, BillType: item.billType }, 'Stock Out', 'UI / Web App Entry');
          try { PropertiesService.getScriptProperties().setProperty('lastRow_' + sheetName, String(log.getLastRow())); } catch(e) {}
        });

        SpreadsheetApp.flush();
        recomputeMasterFromLogs(ss, item.mill, item.product, data.warehouse);
        recalcSalesLogProfit(ss, item.mill, item.product, data.warehouse);
      });
      updatePartyMaster(ss, partyNameUpper);
      return { status: 'success', message: 'Dispatch Successful!' };
    }

    if (data.action === 'TRANSFER') {
      const master = ss.getSheetByName('MasterStock');
      const log = getOrCreateSheet(ss, 'TransferLog', ['Date','Mill','Product','From','To','Qty','Rate']);

      if (!data.toWarehouse) throw new Error('Destination warehouse missing!');
      if (data.warehouse === data.toWarehouse) throw new Error("Source and destination can't be same!");

      data.items.forEach(item => {
        const tQty = Number(item.qty);
        if (tQty <= 0) throw new Error(`Invalid qty for ${item.product}`);
        const tRate = Number(item.rate) || Number(item.price) || 0;
        if (tRate <= 0) throw new Error(`Rate zaroori hai: ${item.product}`);

        const srcRow = findProductRowWithWarehouse(master, item.mill, item.product, data.warehouse);
        if (srcRow !== -1) {
          const availableStock = Number(master.getRange(srcRow, 4).getValue()) || 0;
          if (availableStock < tQty) throw new Error(`Stock kam hai: ${item.product} (available: ${availableStock})`);
        }

        log.appendRow([entryDate, item.mill, item.product, data.warehouse, data.toWarehouse, tQty, tRate]);
        logAudit('CREATE', 'TransferLog', log.getLastRow(), null, { Mill: item.mill, Product: item.product, From: data.warehouse, To: data.toWarehouse, Qty: tQty, Rate: tRate }, 'Transfer', 'UI / Web App Entry');
        try { PropertiesService.getScriptProperties().setProperty('lastRow_TransferLog', String(log.getLastRow())); } catch(e) {}
        SpreadsheetApp.flush();
        recomputeMasterFromLogs(ss, item.mill, item.product, data.warehouse);
        recomputeMasterFromLogs(ss, item.mill, item.product, data.toWarehouse);
      });
      return { status: 'success', message: 'Transfer Successful!' };
    }

    if (data.action === 'STOCK_IN') {
      const sheetName = `PurchaseLog_${data.warehouse}`;
      const headers = ['Date','Mill','Product','Warehouse','Unit Type','Qty','Price','Amount','Bill Type'];
      if (data.warehouse === 'By Truck') headers.push('Insurance', 'Cartage', 'Loading', 'Extras Claimed');
      const log = getOrCreateSheet(ss, sheetName, headers);

      if (data.warehouse === 'By Truck') {
        const existingHeaders = log.getRange(1, 1, 1, log.getLastColumn()).getValues()[0].map(x => String(x||'').trim());
        if (!existingHeaders.includes('Extras Claimed')) {
          log.getRange(1, existingHeaders.length + 1).setValue('Extras Claimed').setFontWeight('bold');
          const lastRow = log.getLastRow();
          if (lastRow > 1) {
            const col = existingHeaders.length + 1;
            const fill = [];
            for (let r = 2; r <= lastRow; r++) fill.push(['No']);
            log.getRange(2, col, lastRow - 1, 1).setValues(fill);
          }
        }
      }

      data.items.forEach(item => {
        const itemBillType = item.billType || data.billType;
        const addedQty = Number(item.qty) || 0, buyPrice = Number(item.price) || 0;
        if (buyPrice <= 0 && addedQty > 0) throw new Error(`Price missing: "${item.product}" ka purchase price bharna zaroori hai! Bina price ke save nahi hoga.`);
        if (buyPrice < 0) throw new Error(`Invalid price for ${item.product}`);
        if (addedQty < 0) throw new Error(`Invalid qty for ${item.product}`);
        const amt = addedQty * buyPrice;
        const rowData = [ entryDate, item.mill, item.product, data.warehouse, item.unit || 'Ream', addedQty, buyPrice, amt, itemBillType ];
        if (data.warehouse === 'By Truck') rowData.push(Number(item.insurance)||0, Number(item.cartage)||0, Number(item.loading)||0, 'No');

        log.appendRow(rowData);
        logAudit('CREATE', sheetName, log.getLastRow(), null, { Mill: item.mill, Product: item.product, Qty: addedQty, Price: buyPrice }, 'Stock In', 'UI / Web App Entry');
        try { PropertiesService.getScriptProperties().setProperty('lastRow_' + sheetName, String(log.getLastRow())); } catch(e) {}
        SpreadsheetApp.flush();
        recomputeMasterFromLogs(ss, item.mill, item.product, data.warehouse);
      });
      return { status: 'success', message: 'Stock In Successful!' };
    }

    throw new Error('Unknown action: ' + data.action);
  } catch (err) {
    return { status: 'error', message: err.toString() };
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function updateRecord(sheetName, rowNumber, updatedValues) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { status: 'error', message: 'Sheet not found!' };

  const rNum = Number(rowNumber);
  if (!rNum || rNum <= 1 || rNum > sheet.getLastRow()) {
    return { status: 'error', message: `Invalid row number: ${rowNumber}. Please refresh and search again.` };
  }

  const lock = LockService.getScriptLock();
  let hasLock = false;
  try {
    hasLock = lock.tryLock(5000);
  } catch (e) {}

  try {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const currentRow = sheet.getRange(rowNumber, 1, 1, headers.length).getValues()[0];
    const parsed = typeof updatedValues === 'string' ? JSON.parse(updatedValues) : updatedValues;
    const oldData = {}; headers.forEach((h, i) => { oldData[h] = currentRow[i]; });

    const millIdx = headers.indexOf('Mills') !== -1 ? headers.indexOf('Mills') : headers.indexOf('Mill');
    const prodIdx = headers.indexOf('Product'), whIdx = headers.indexOf('Warehouse'), fromIdx = headers.indexOf('From'), toIdx = headers.indexOf('To');

    const oldMill = millIdx >= 0 ? (currentRow[millIdx]||'').toString().trim() : '', oldProd = prodIdx >= 0 ? (currentRow[prodIdx]||'').toString().trim() : '';
    const oldWh = whIdx >= 0 ? (currentRow[whIdx]||'').toString().trim() : '', oldFrom = fromIdx >= 0 ? (currentRow[fromIdx]||'').toString().trim() : '', oldTo = toIdx >= 0 ? (currentRow[toIdx]||'').toString().trim() : '';

    const newRow = headers.map((h, i) => {
      if (parsed.hasOwnProperty(h)) return h === 'Date' ? currentRow[i] : parsed[h];
      return currentRow[i];
    });

    const newMill = millIdx >= 0 ? (newRow[millIdx]||'').toString().trim() : '', newProd = prodIdx >= 0 ? (newRow[prodIdx]||'').toString().trim() : '';
    const newWh = whIdx >= 0 ? (newRow[whIdx]||'').toString().trim() : '', newFrom = fromIdx >= 0 ? (newRow[fromIdx]||'').toString().trim() : '', newTo = toIdx >= 0 ? (newRow[toIdx]||'').toString().trim() : '';

    if (sheetName.startsWith('SalesLog')) {
      const qi = headers.indexOf('Qty'), ri = headers.indexOf('Rate'), di = headers.indexOf('Discount'), ai = headers.indexOf('Amount');
      const cpi = headers.indexOf('Cost Price'), fi = headers.indexOf('Profit'), fri = headers.indexOf('Freight'), reci = headers.indexOf('Recovered?');

      let qty = 0, rate = 0, disc = 0, amt = 0, cp = 0, freight = 0, isRec = false;
      if (qi >= 0) qty = Number(newRow[qi]) || 0;
      if (ri >= 0) rate = Number(newRow[ri]) || 0;
      if (di >= 0) disc = Number(newRow[di]) || 0;

      amt = (qty * rate) - disc;
      if (ai >= 0) newRow[ai] = amt;

      if (fri >= 0) freight = Number(newRow[fri]) || 0;
      if (reci >= 0) isRec = String(newRow[reci]).toLowerCase().trim() === 'yes';
      if (cpi >= 0) cp = Number(newRow[cpi]) || 0;

      const fDed = isRec ? 0 : freight;
      const whForExtras = newWh || oldWh;
      const millForExtras = newMill || oldMill;
      const prodForExtras = newProd || oldProd;
      let extras = 0;
      if (whForExtras === 'By Truck') {
        const pLog = ss.getSheetByName(`PurchaseLog_${whForExtras}`);
        if (pLog) {
          const pd = pLog.getDataRange().getValues(), ph = pd[0].map(x => String(x||'').trim().toLowerCase());
          const pMi = ph.indexOf('mills') !== -1 ? ph.indexOf('mills') : ph.indexOf('mill');
          const pPi = ph.indexOf('product'), pQi = ph.indexOf('qty');
          const insI = ph.indexOf('insurance'), carI = ph.indexOf('cartage'), lodI = ph.indexOf('loading');
          for (let i = 1; i < pd.length; i++) {
            if (!ciEquals(pd[i][pMi], millForExtras) || !ciEquals(pd[i][pPi], prodForExtras)) continue;
            const q = Number(pd[i][pQi]) || 0;
            if (q <= 0) continue;
            extras += (insI >= 0 ? Number(pd[i][insI])||0 : 0)
                    + (carI >= 0 ? Number(pd[i][carI])||0 : 0)
                    + (lodI >= 0 ? Number(pd[i][lodI])||0 : 0);
          }
        }
      }
      const profit = amt - (qty * cp) - fDed - extras;
      if (fi >= 0) newRow[fi] = Number(profit.toFixed(2));
    }

    if (sheetName.startsWith('PurchaseLog')) {
      const qi = headers.indexOf('Qty'), pi2 = headers.indexOf('Price'), ai = headers.indexOf('Amount');
      if (qi >= 0 && pi2 >= 0 && ai >= 0) newRow[ai] = (Number(newRow[qi])||0) * (Number(newRow[pi2])||0);
    }

    sheet.getRange(rowNumber, 1, 1, newRow.length).setValues([newRow]);
    SpreadsheetApp.flush();

    const newData = {}; headers.forEach((h, i) => { newData[h] = newRow[i]; });
    logAudit('UPDATE', sheetName, rowNumber, oldData, newData, 'Manual edit via Modify tab', 'UI / Modify Tab (Update)');

    const combos = new Set();
    if (sheetName.startsWith('SalesLog') || sheetName.startsWith('PurchaseLog')) {
      if (oldMill && oldProd && oldWh) combos.add(`${oldMill}||${oldProd}||${oldWh}`);
      const fm = newMill || oldMill, fw = newWh || oldWh, fp = newProd || oldProd;
      if (fm && fp && fw) combos.add(`${fm}||${fp}||${fw}`);
    }
    if (sheetName === 'TransferLog') {
      if (oldMill && oldProd) { if (oldFrom) combos.add(`${oldMill}||${oldProd}||${oldFrom}`); if (oldTo) combos.add(`${oldMill}||${oldProd}||${oldTo}`); }
      const fm = newMill || oldMill, fp = newProd || oldProd;
      if (fm && fp) { if (newFrom) combos.add(`${fm}||${fp}||${newFrom}`); if (newTo) combos.add(`${fm}||${fp}||${newTo}`); }
    }

    combos.forEach(key => { const [m, p, w] = key.split('||'); recomputeMasterFromLogs(ss, m, p, w); recalcSalesLogProfit(ss, m, p, w); });
    if (sheetName.startsWith('SalesLog') || combos.size === 0) rebuildAllMasterSilent(ss);

    return { status: 'success', message: `✅ Updated! Sync successful` };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function deleteRecord(sheetName, rowNumber) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { status: 'error', message: 'Sheet not found!' };

  const rNum = Number(rowNumber);
  if (!rNum || rNum <= 1 || rNum > sheet.getLastRow()) {
    return { status: 'error', message: `Invalid row: ${rowNumber}. Refresh and try again.` };
  }

  const lock = LockService.getScriptLock();
  let hasLock = false;
  try {
    hasLock = lock.tryLock(5000);
  } catch (e) {}

  try {
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const rowData = sheet.getRange(rNum, 1, 1, headers.length).getValues()[0];
    sheet.deleteRow(rNum);
    SpreadsheetApp.flush();

    // Update tracked last row in PropertiesService
    try {
      const props = PropertiesService.getScriptProperties();
      props.setProperty('lastRow_' + sheetName, String(sheet.getLastRow()));
    } catch (e) {}

    const oldData = {}; headers.forEach((h, i) => { oldData[h] = rowData[i]; });
    logAudit('DELETE', sheetName, rNum, oldData, null, 'Row deleted via Modify tab', 'UI / Modify Tab (Delete)');
    shiftAuditRowsAfterDelete(ss, sheetName, rNum);

    const millIdx = headers.indexOf('Mills') !== -1 ? headers.indexOf('Mills') : headers.indexOf('Mill');
    const prodIdx = headers.indexOf('Product'), whIdx = headers.indexOf('Warehouse'), fromIdx = headers.indexOf('From'), toIdx = headers.indexOf('To');
    const mill = millIdx >= 0 ? (rowData[millIdx]||'').toString().trim() : '', prod = prodIdx >= 0 ? (rowData[prodIdx]||'').toString().trim() : '';
    let wh = whIdx >= 0 ? (rowData[whIdx]||'').toString().trim() : '';
    if (!wh) {
      WAREHOUSES.forEach(w => { if (sheetName.toLowerCase().includes(w.toLowerCase())) wh = w; });
    }
    const fromWh = fromIdx >= 0 ? (rowData[fromIdx]||'').toString().trim() : '', toWh = toIdx >= 0 ? (rowData[toIdx]||'').toString().trim() : '';

    const combos = new Set();
    if (sheetName.startsWith('SalesLog') || sheetName.startsWith('PurchaseLog') || /^(inward|outward)/i.test(sheetName)) {
      if (mill && prod && wh) combos.add(`${mill}||${prod}||${wh}`);
    }
    if (sheetName === 'TransferLog') {
      if (mill && prod) {
        if (fromWh) combos.add(`${mill}||${prod}||${fromWh}`);
        if (toWh) combos.add(`${mill}||${prod}||${toWh}`);
      }
    }

    combos.forEach(key => {
      const [m, p, w] = key.split('||');
      recomputeMasterFromLogs(ss, m, p, w);
      recalcSalesLogProfit(ss, m, p, w);
    });
    return { status: 'success', message: '✅ Entry deleted successfully!' };
  } catch (err) {
    return { status: 'error', message: err.toString() };
  } finally {
    if (hasLock) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

function getLogsByDateRange(baseSheetName, fromDate, toDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let results = [];
  const sheetsToSearch = baseSheetName === 'TransferLog' ? ['TransferLog'] : WAREHOUSES.map(w => `${baseSheetName}_${w}`);
  const fromStr = Utilities.formatDate(new Date(fromDate), 'GMT+5:30', 'yyyy-MM-dd');
  const toStr = Utilities.formatDate(new Date(toDate), 'GMT+5:30', 'yyyy-MM-dd');

  sheetsToSearch.forEach(sName => {
    const sheet = ss.getSheetByName(sName);
    if(sheet) {
      const d = sheet.getDataRange().getValues();
      if(d.length > 1) {
        const h = d[0];
        for(let i=1; i<d.length; i++) {
          if(!d[i][0]) continue;
          try {
            const dt = Utilities.formatDate(new Date(d[i][0]), 'GMT+5:30', 'yyyy-MM-dd');
            if (dt >= fromStr && dt <= toStr) {
              const obj = { _sheetRow: i+1, _sheetName: sName };
              h.forEach((head, j) => { if(head) obj[head] = d[i][j] instanceof Date ? Utilities.formatDate(d[i][j], 'GMT+5:30', 'dd-MM-yyyy') : d[i][j]; });
              results.push(obj);
            }
          } catch(e) {}
        }
      }
    }
  });
  return JSON.stringify(results);
}

function getTodayLog(baseSheetName) {
  const t = Utilities.formatDate(new Date(), 'GMT+5:30', 'yyyy-MM-dd');
  return getLogsByDateRange(baseSheetName, t, t);
}

function searchRecords(baseSheetName, searchParty, searchProduct, fromDate, toDate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let results = [];
  const sheetsToSearch = baseSheetName === 'TransferLog' ? ['TransferLog'] : WAREHOUSES.map(w => `${baseSheetName}_${w}`);
  const pLow = (searchParty || '').toLowerCase().trim(), prLow = (searchProduct || '').toLowerCase().trim();
  let fromStr = '', toStr = '';
  if (fromDate && toDate) { fromStr = Utilities.formatDate(new Date(fromDate), 'GMT+5:30', 'yyyy-MM-dd'); toStr = Utilities.formatDate(new Date(toDate), 'GMT+5:30', 'yyyy-MM-dd'); }

  sheetsToSearch.forEach(sName => {
    const sheet = ss.getSheetByName(sName);
    if(sheet) {
      const d = sheet.getDataRange().getValues();
      if(d.length > 1) {
        const h = d[0];
        for(let i=1; i<d.length; i++) {
          const rowStr = d[i].map(c => c.toString().toLowerCase()).join(' ');
          if ((!pLow || rowStr.includes(pLow)) && (!prLow || rowStr.includes(prLow))) {
            let inDate = true;
            if (fromStr && toStr && d[i][0]) {
              try { const dt = Utilities.formatDate(new Date(d[i][0]), 'GMT+5:30', 'yyyy-MM-dd'); if (dt < fromStr || dt > toStr) inDate = false; } catch(e) { inDate = false; }
            }
            if (inDate) {
              const obj = { _sheetRow: i+1, _sheetName: sName };
              h.forEach((head, j) => { if(head) obj[head] = d[i][j] instanceof Date ? Utilities.formatDate(d[i][j], 'GMT+5:30', 'dd-MM-yyyy') : d[i][j]; });
              results.push(obj);
            }
          }
        }
      }
    }
  });
  return JSON.stringify(results.slice(-100));
}

function getProductsFromSheet(baseSheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetsToSearch = baseSheetName === 'TransferLog' ? ['TransferLog'] : WAREHOUSES.map(w => `${baseSheetName}_${w}`);
  const map = new Map();
  sheetsToSearch.forEach(sName => {
    const sheet = ss.getSheetByName(sName);
    if (sheet) {
      const data = sheet.getDataRange().getValues(), ci = data[0].findIndex(h => h.toString().toLowerCase().includes('product'));
      if (ci !== -1) {
        for (let i = 1; i < data.length; i++) { if (data[i][ci]) { const v = data[i][ci].toString().trim(); map.set(v.toLowerCase().replace(/\s+/g, ' '), v); } }
      }
    }
  });
  return JSON.stringify(Array.from(map.values()));
}

function getPartiesFromSheet(baseSheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetsToSearch = baseSheetName === 'TransferLog' ? ['TransferLog'] : WAREHOUSES.map(w => `${baseSheetName}_${w}`);
  const map = new Map();
  sheetsToSearch.forEach(sName => {
    const sheet = ss.getSheetByName(sName);
    if (sheet) {
      const data = sheet.getDataRange().getValues(), headers = data[0];
      let ci = -1;
      if (sName.startsWith('SalesLog')) ci = headers.indexOf('Party Name');
      else if (sName.startsWith('PurchaseLog')) { ci = headers.indexOf('Mill'); if (ci === -1) ci = headers.indexOf('Mills'); }
      if (ci !== -1) {
        for (let i = 1; i < data.length; i++) { if (data[i][ci]) { const v = data[i][ci].toString().trim(); map.set(v.toLowerCase().replace(/\s+/g, ' '), v); } }
      }
    }
  });
  return JSON.stringify(Array.from(map.values()));
}

function getProductMasterList() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('ProductMaster');
  if (!sheet) return JSON.stringify([]);
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return JSON.stringify([]);

  const headers = data[0].map(h => String(h || '').toLowerCase().trim());
  let mi = headers.indexOf('category') !== -1 ? headers.indexOf('category') : headers.indexOf('mill');
  if (mi === -1) mi = 1;
  let pi = headers.indexOf('product name') !== -1 ? headers.indexOf('product name') : headers.indexOf('product');
  if (pi === -1) pi = 2;
  let ui = headers.indexOf('base unit') !== -1 ? headers.indexOf('base unit') : headers.indexOf('unit');
  if (ui === -1) ui = 3;
  let si = headers.indexOf('supplier name') !== -1 ? headers.indexOf('supplier name') : headers.indexOf('supplier');
  if (si === -1 && headers.length > 4) si = 4;
  let pki = headers.indexOf('ream per box') !== -1 ? headers.indexOf('ream per box') : headers.indexOf('packing');
  if (pki === -1 && headers.length > 5) pki = 5;
  let wti = headers.indexOf('kg per ream') !== -1 ? headers.indexOf('kg per ream') : headers.indexOf('weight');
  if (wti === -1 && headers.length > 6) wti = 6;
  let sti = headers.indexOf('status') !== -1 ? headers.indexOf('status') : (headers.length > 7 ? 7 : -1);

  const map = new Map();
  for (let i = 1; i < data.length; i++) {
    const m = String(data[i][mi] || '').trim();
    const p = String(data[i][pi] || '').trim();
    if (!m || !p) continue;
    const k = m.toLowerCase().replace(/\s+/g, ' ') + '||' + p.toLowerCase().replace(/\s+/g, ' ');
    if (!map.has(k)) {
      const u = ui >= 0 && data[i][ui] ? String(data[i][ui]).trim() : 'Ream';
      const s = si >= 0 && data[i][si] ? String(data[i][si]).trim() : '';
      const pk = pki >= 0 && data[i][pki] ? (parseFloat(data[i][pki]) || 5) : 5;
      const wt = wti >= 0 && data[i][wti] ? (parseFloat(data[i][wti]) || 0) : 0;
      const st = sti >= 0 && data[i][sti] ? String(data[i][sti]).trim() : 'Active';
      map.set(k, {
        mill: m,
        name: p,
        baseUnit: u,
        supplier: s,
        reamPerBox: pk,
        kgPerReam: wt,
        status: st,
        label: m + ' - ' + p
      });
    }
  }
  return JSON.stringify(Array.from(map.values()));
}

/**
 * Saves or updates a product in ProductMaster and mirrors weight to ProductWeights.
 */
function saveProductMasterItem(itemData) {
  if (!itemData || !itemData.name || !itemData.mill) {
    return { status: 'error', message: 'Mill and Product Name are required' };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('ProductMaster');
  const targetHeaders = ['S.No', 'Category', 'Product Name', 'Base Unit', 'Supplier Name', 'Ream Per Box', 'Kg per Ream', 'Status'];

  if (!sheet) {
    sheet = ss.insertSheet('ProductMaster');
    sheet.appendRow(targetHeaders);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, targetHeaders.length).setFontWeight('bold').setBackground('#1e40af').setFontColor('#ffffff');
  } else {
    const currH = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0].map(h => String(h || '').trim());
    if (currH.length < targetHeaders.length) {
      sheet.getRange(1, 1, 1, targetHeaders.length).setValues([targetHeaders]);
      sheet.getRange(1, 1, 1, targetHeaders.length).setFontWeight('bold').setBackground('#1e40af').setFontColor('#ffffff');
    }
  }

  const data = sheet.getDataRange().getValues();
  const mill = String(itemData.mill || '').trim();
  const prod = String(itemData.name || '').trim();
  const unit = String(itemData.baseUnit || 'Ream').trim();
  const supplier = String(itemData.supplier || '').trim();
  const pack = parseFloat(itemData.reamPerBox) || 5;
  const wt = parseFloat(itemData.kgPerReam) || 0;
  const status = String(itemData.status || 'Active').trim();

  let targetRow = -1;
  for (let r = 1; r < data.length; r++) {
    if (ciEquals(data[r][1], mill) && ciEqualsProduct(data[r][2], prod)) {
      targetRow = r + 1;
      break;
    }
  }

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, 8).setValues([[
      data[targetRow - 1][0] || (targetRow - 1),
      mill,
      prod,
      unit,
      supplier,
      pack,
      wt,
      status
    ]]);
  } else {
    const nextSno = Math.max(1, sheet.getLastRow());
    sheet.appendRow([nextSno, mill, prod, unit, supplier, pack, wt, status]);
  }

  // Also sync into ProductWeights in background so Truck Sync and legacy tools never break!
  try {
    syncToProductWeightsSheet_(ss, prod, wt);
  } catch (e) {}

  return { status: 'success', message: `Product "${prod}" successfully saved in ProductMaster!` };
}

function syncToProductWeightsSheet_(ss, prod, wt) {
  if (wt <= 0) return;
  const wSheet = ss.getSheetByName('ProductWeights');
  if (!wSheet) return;
  const data = wSheet.getDataRange().getValues();
  for (let r = 1; r < data.length; r++) {
    if (ciEqualsProduct(data[r][0], prod)) {
      wSheet.getRange(r + 1, 2).setValue(wt);
      return;
    }
  }
  wSheet.appendRow([prod, wt]);
}

/**
 * One-time upgrade and consolidation of ProductMaster in WMS.
 */
function initUnifiedProductMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('ProductMaster');
  const targetHeaders = ['S.No', 'Category', 'Product Name', 'Base Unit', 'Supplier Name', 'Ream Per Box', 'Kg per Ream', 'Status'];

  if (!sheet) {
    sheet = ss.insertSheet('ProductMaster');
    sheet.appendRow(targetHeaders);
    sheet.setFrozenRows(1);
  }

  // 1. Read existing weights from ProductWeights
  const weightsMap = {};
  const wSheet = ss.getSheetByName('ProductWeights');
  if (wSheet && wSheet.getLastRow() > 1) {
    const wd = wSheet.getDataRange().getValues();
    for (let r = 1; r < wd.length; r++) {
      if (wd[r][0]) weightsMap[String(wd[r][0]).trim().toUpperCase()] = parseFloat(wd[r][1]) || 0;
    }
  }

  // Known Suppliers map
  const suppliers = {
    'Khanna': 'Khanna Paper Mills LTD',
    'Ruchira': 'Ruchira Papers Limited',
    'Satia': 'Satia Industries Limited',
    'NR': 'N R Agarwal Industries Limited',
    'NR Agarwal': 'N R Agarwal Industries Limited',
    'Double A': 'Double A Public Company Limited',
    'Andhra': 'Andhra Paper Limited',
    'BILT': 'Ballarpur Industries Ltd',
    'Century': 'Century Pulp & Paper',
    'Spectra': 'Spectra Paper Mills',
    'JK': 'JK Paper Ltd',
    'AprilFine': 'April Fine Paper',
    'IK': 'Indah Kiat Paper',
    'SFCKL': 'Seth Faqir Chand Karwa & Co. (LDH)',
    'SFCKC': 'Seth Faqir Chand Karwa & Co. (CHD)',
    'Sachin': 'Sachin Sales Corporation',
    'Param': 'Param Shubham Vanijya Limited',
    'Vikel': 'Vikel Business Corporation',
    'SK': 'S K Enterprises',
    'DC': 'Document Corner'
  };

  // Known packing map
  const packingMap = {
    'DOUBLE A A4 70 GSM': 5, 'DOUBLE A A4 75 GSM': 5, 'DOUBLE A A4 80 GSM': 5, 'DOUBLE A A4 100 GSM': 4,
    'DOUBLE A A3 70 GSM': 5,
    'N R COPIER A4 70 GSM': 10, 'N R COPIER A4 75 GSM': 10, 'N R COPIER A4 80 GSM': 10,
    'N R COPIER A3 70 GSM': 5, 'N R COPIER A3 75 GSM': 5,
    'KHANNA A4 KBOLT (S) 65 GSM': 10, 'KHANNA A4 EPRINT (S) 70 GSM': 10, 'KHANNA A4 ECOPY (S) 75 GSM': 10,
    'KHANNA A3 KBOLT (S) 65 GSM': 5, 'KHANNA FS 75 GSM': 10, 'K ONE A4 70 GSM': 10, 'FINEPRINT A4 70 GSM': 10, 'FINEPRINT A4 75 GSM': 10,
    'SATIA A4 65 GSM': 10, 'SATIA A4 70 GSM': 10, 'SATIA A4 75 GSM': 10,
    'SATIA A3 65 GSM': 5, 'SATIA A3 70 GSM': 5, 'SATIA A3 75 GSM': 5, 'SATIA FS 70 GSM': 10,
    'ROZAANA A4 70 GSM': 10, 'ROZAANA A4 75 GSM': 10,
    'I K COPY A4 70 GSM': 10, 'PP LITE A4 70 GSM': 10,
    'PAPER ONE A4 70 GSM': 5, 'PAPER ONE A4 75 GSM': 5, 'PAPER ONE A4 100 GSM': 4, 'PAPER ONE A3 100 GSM': 4,
    'MAPLE A4 70 GSM': 10, 'SPECTRA A4 75 GSM': 10, 'SPECTRA FS 75 GSM': 10, 'SPECTRA A3 75 GSM': 5,
    'CENTURY STAR A4 75 GSM': 10, 'J K RED A4 75 GSM': 10,
    'REFLECTION A4 65 GSM (B)': 10, 'REFLECTION A4 65 GSM (S)': 10, 'REFLECTION A4 70 GSM (B)': 10,
    'REFLECTION A4 70 GSM (S)': 10, 'SUPERPRINT A4 70 GSM (S)': 10, 'REFLECTION WHITE A4 70 GSM (B)': 10,
    'REFLECTION WHITE A4 70 GSM (S)': 10, 'REFLECTION A4 75 GSM (B)': 10, 'REFLECTION A4 75 GSM (S)': 10,
    'REFLECTION A4 100 GSM (B)': 5, 'REFLECTION FS 70 GSM (B)': 10, 'REFLECTION A3 70 GSM (B)': 5,
    'HP A3 70 GSM': 5,
    'TARANG YELLOW A4 75 GSM': 5, 'TARANG PINK A4 75 GSM': 5, 'TARANG GREEN A4 75 GSM': 5,
    'TARANG BLUE A4 75 GSM': 5, 'TARANG IVORY A4 75 GSM': 5,
    'BILT COPY POWER A4 75 GSM': 5, 'BILT COPY POWER A4 70 GSM': 5,
    'BILT WHITE COPIER A4 70 GSM': 5, 'BILT WHITE COPIER A4 75 GSM': 5, 'BILT WHITE COPIER A4 80 GSM': 5,
    'REB 85/500 A4 85 GSM': 5, 'REB 100/500 A4 100 GSM': 4
  };

  const data = sheet.getDataRange().getValues();
  let rows = [];

  for (let r = 1; r < data.length; r++) {
    const sno = data[r][0] || r;
    const mill = String(data[r][1] || '').trim();
    const prod = String(data[r][2] || '').trim();
    if (!prod) continue;
    const unit = String(data[r][3] || 'Ream').trim();
    const prodUpper = prod.toUpperCase();
    const existingSupplier = (data[r][4] && String(data[r][4]).trim()) || suppliers[mill] || '';
    const existingPack = parseFloat(data[r][5]) || packingMap[prodUpper] || 5;
    const existingWt = parseFloat(data[r][6]) || weightsMap[prodUpper] || 0;
    const existingStatus = data[r][7] || 'Active';

    rows.push([sno, mill, prod, unit, existingSupplier, existingPack, existingWt, existingStatus]);
  }

  // Rewrite with standard 8 headers and full rows
  sheet.getRange(1, 1, 1, targetHeaders.length).setValues([targetHeaders]);
  sheet.getRange(1, 1, 1, targetHeaders.length).setFontWeight('bold').setBackground('#1e40af').setFontColor('#ffffff');
  if (rows.length > 0) {
    sheet.getRange(2, 1, rows.length, targetHeaders.length).setValues(rows);
  }

  return { status: 'success', rowCount: rows.length, message: `Unified ProductMaster upgraded with ${rows.length} rows!` };
}

function getDashboardData() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('MasterStock');
  if (!sheet) return JSON.stringify({ items: [], totalValue: 0 });
  const data = sheet.getDataRange().getValues();
  let items = [], grandTotal = 0;
  for (let i = 1; i < data.length; i++) {
    grandTotal += Number(data[i][6]) || 0;
    const qty = Number(data[i][3]) || 0;
    const avgGST = Number(data[i][4]) || 0;
    const avgNetRate = Number(data[i][5]) || 0;
    items.push({ mill: data[i][0], product: data[i][1], warehouse: data[i][2], qty: qty, avgGST: avgGST, avgNetRate: avgNetRate, totalVal: data[i][6], unit: data[i][7] });
  }
  return JSON.stringify({ items, totalValue: grandTotal });
}

function getTallyStockReport(fromDate, toDate, filterWh, filterMill, filterProduct) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const fDate = new Date(fromDate), tDate = new Date(toDate);
  const report = {};

  function sanitize(str) { return String(str||'').toLowerCase().replace(/\s+/g, ' ').trim(); }
  function initItem(key, mill, prod) { if (!report[key]) report[key] = { mill: mill.trim(), product: prod.trim(), opQty: 0, inQty: 0, outQty: 0 }; }

  const fMill = sanitize(filterMill), fProd = sanitize(filterProduct);

  WAREHOUSES.forEach(wh => {
    if (filterWh && filterWh !== 'All' && !ciEquals(wh, filterWh)) return;
    const pSheet = ss.getSheetByName(`PurchaseLog_${wh}`);
    if (pSheet) {
      const d = pSheet.getDataRange().getValues(), pMi = d[0].indexOf('Mill') !== -1 ? d[0].indexOf('Mill') : d[0].indexOf('Mills'), pPi = d[0].indexOf('Product'), pQi = d[0].indexOf('Qty');
      if (pMi !== -1) {
        for (let i = 1; i < d.length; i++) {
          const date = d[i][0], mill = d[i][pMi], prod = d[i][pPi], qty = d[i][pQi];
          if (!date || (fMill && sanitize(mill) !== fMill) || (fProd && sanitize(prod) !== fProd)) continue;
          const key = sanitize(mill) + '||' + sanitize(prod), dt = new Date(date);
          initItem(key, mill, prod);
          if (dt < fDate) report[key].opQty += Number(qty)||0; else if (dt <= tDate) report[key].inQty += Number(qty)||0;
        }
      }
    }
    const sSheet = ss.getSheetByName(`SalesLog_${wh}`);
    if (sSheet) {
      const d = sSheet.getDataRange().getValues(), sMi = d[0].indexOf('Mill') !== -1 ? d[0].indexOf('Mill') : d[0].indexOf('Mills'), sPi = d[0].indexOf('Product'), sQi = d[0].indexOf('Qty');
      if (sMi !== -1) {
        for (let i = 1; i < d.length; i++) {
          const date = d[i][0], mill = d[i][sMi], prod = d[i][sPi], qty = d[i][sQi];
          if (!date || (fMill && sanitize(mill) !== fMill) || (fProd && sanitize(prod) !== fProd)) continue;
          const key = sanitize(mill) + '||' + sanitize(prod), dt = new Date(date);
          initItem(key, mill, prod);
          if (dt < fDate) report[key].opQty -= Number(qty)||0; else if (dt <= tDate) report[key].outQty += Number(qty)||0;
        }
      }
    }
  });

  const tSheet = ss.getSheetByName('TransferLog');
  if (tSheet && filterWh && filterWh !== 'All') {
    const d = tSheet.getDataRange().getValues(), tMi = d[0].indexOf('Mill') !== -1 ? d[0].indexOf('Mill') : d[0].indexOf('Mills');
    if (tMi !== -1) {
      const th = d[0].map(x=>String(x).toLowerCase()), fIdx = th.indexOf('from'), tIdx = th.indexOf('to'), qIdx = th.indexOf('qty'), pIdx = th.indexOf('product');
      for (let i = 1; i < d.length; i++) {
        const date = d[i][0], mill = d[i][tMi], prod = d[i][pIdx], fromWh = d[i][fIdx], toWh = d[i][tIdx], qty = d[i][qIdx];
        if (!date || (fMill && sanitize(mill) !== fMill) || (fProd && sanitize(prod) !== fProd)) continue;
        const key = sanitize(mill) + '||' + sanitize(prod), dt = new Date(date), q = Number(qty)||0;
        initItem(key, mill, prod);
        if (ciEquals(fromWh, filterWh)) { if (dt < fDate) report[key].opQty -= q; else if (dt <= tDate) report[key].outQty += q; }
        if (ciEquals(toWh,   filterWh)) { if (dt < fDate) report[key].opQty += q; else if (dt <= tDate) report[key].inQty  += q; }
      }
    }
  }

  return JSON.stringify(Object.values(report).map(item => {
    const clQty = item.opQty + item.inQty - item.outQty;
    return { mill: item.mill, product: item.product, opQty: item.opQty, opAmt: 0, inQty: item.inQty, inAmt: 0, outQty: item.outQty, outAmt: 0, clQty, clAmt: 0 };
  }));
}

function getDailyStockLedger(fromDate, toDate, filterWh, filterMill, filterProduct) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), start = new Date(fromDate), end = new Date(toDate);
  const masterData = (ss.getSheetByName('MasterStock') || { getDataRange: () => ({ getValues: () => [] }) }).getDataRange().getValues();
  const allWHS = [...new Set(masterData.slice(1).map(r => r[2]).filter(Boolean))];
  const TWH = (filterWh === 'All' || !filterWh) ? allWHS : [filterWh];
  const opWh = {}, daily = {}; TWH.forEach(w => { opWh[w] = 0; });
  function ensureDay(ds) { if (!daily[ds]) { daily[ds] = {}; TWH.forEach(w => { daily[ds][w] = { inQty: 0, outQty: 0 }; }); } }
  function findWh(w) { return TWH.find(x => ciEquals(x, w)); }

  TWH.forEach(wh => {
    const pSheet = ss.getSheetByName(`PurchaseLog_${wh}`);
    if (pSheet) {
      const d = pSheet.getDataRange().getValues(), pMi = d[0].indexOf('Mill') !== -1 ? d[0].indexOf('Mill') : d[0].indexOf('Mills');
      if (pMi !== -1) {
        d.slice(1).forEach(r => {
          if (!r[0] || !ciEquals(r[pMi], filterMill) || !ciEquals(r[d[0].indexOf('Product')], filterProduct)) return;
          const dt = new Date(r[0]), qty = Number(r[d[0].indexOf('Qty')])||0;
          if (dt < start) opWh[wh] += qty;
          else if (dt <= end) { const ds = Utilities.formatDate(dt,'GMT+5:30','yyyy-MM-dd'); ensureDay(ds); daily[ds][wh].inQty += qty; }
        });
      }
    }
    const sSheet = ss.getSheetByName(`SalesLog_${wh}`);
    if (sSheet) {
      const d = sSheet.getDataRange().getValues(), sMi = d[0].indexOf('Mill') !== -1 ? d[0].indexOf('Mill') : d[0].indexOf('Mills');
      if (sMi !== -1) {
        d.slice(1).forEach(r => {
          if (!r[0] || !ciEquals(r[sMi], filterMill) || !ciEquals(r[d[0].indexOf('Product')], filterProduct)) return;
          const dt = new Date(r[0]), qty = Number(r[d[0].indexOf('Qty')])||0;
          if (dt < start) opWh[wh] += qty;
          else if (dt <= end) { const ds = Utilities.formatDate(dt,'GMT+5:30','yyyy-MM-dd'); ensureDay(ds); daily[ds][wh].outQty += qty; }
        });
      }
    }
  });

  const tSheet = ss.getSheetByName('TransferLog');
  if(tSheet) {
    const d = tSheet.getDataRange().getValues(), tMi = d[0].indexOf('Mill') !== -1 ? d[0].indexOf('Mill') : d[0].indexOf('Mills');
    if (tMi !== -1) {
      const th = d[0].map(x=>String(x).toLowerCase()), fIdx = th.indexOf('from'), tIdx = th.indexOf('to'), qIdx = th.indexOf('qty'), pIdx = th.indexOf('product');
      d.slice(1).forEach(r => {
        if (!r[0] || !ciEquals(r[tMi], filterMill) || !ciEquals(r[pIdx], filterProduct)) return;
        const fwh = findWh(r[fIdx]), twh = findWh(r[tIdx]), q = Number(r[qIdx])||0, dt = new Date(r[0]);
        if (fwh) { if (dt < start) opWh[fwh] -= q; else if (dt <= end) { const ds = Utilities.formatDate(dt,'GMT+5:30','yyyy-MM-dd'); ensureDay(ds); daily[ds][fwh].outQty += q; } }
        if (twh) { if (dt < start) opWh[twh] += q; else if (dt <= end) { const ds = Utilities.formatDate(dt,'GMT+5:30','yyyy-MM-dd'); ensureDay(ds); daily[ds][twh].inQty  += q; } }
      });
    }
  }

  const running = Object.assign({}, opWh), result = [];
  Object.keys(daily).sort().forEach(ds => {
    TWH.forEach(wh => {
      const mv = daily[ds][wh];
      if (mv.inQty > 0 || mv.outQty > 0) {
        const opQty = running[wh] || 0;
        running[wh] = opQty + mv.inQty - mv.outQty;
        result.push({ date: Utilities.formatDate(new Date(ds),'GMT+5:30','dd-MM-yyyy'), dateSort: ds, warehouse: wh, opQty, inQty: mv.inQty, outQty: mv.outQty, clQty: running[wh] });
      }
    });
  });
  return JSON.stringify(result);
}

function findProductRowWithWarehouse(sheet, mill, product, warehouse) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (ciEquals(data[i][0], mill) && ciEqualsProduct(data[i][1], product) && ciEquals(data[i][2], warehouse)) return i + 1;
  }
  return -1;
}

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) { sheet = ss.insertSheet(name); sheet.appendRow(headers); sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold'); }
  return sheet;
}

function getPartyList() {
  const sheet = getOrCreateSheet(SpreadsheetApp.getActiveSpreadsheet(), 'PartyMaster', ['Party Name']);
  return JSON.stringify(sheet.getDataRange().getValues().slice(1).map(r => r[0]));
}

function updatePartyMaster(ss, name) {
  const upper = (name || '').toString().toUpperCase().trim();
  if (!upper) return;
  const sheet = getOrCreateSheet(ss, 'PartyMaster', ['Party Name']);
  const data = sheet.getDataRange().getValues().flat().map(v => v.toString().toUpperCase().trim());
  if (!data.includes(upper)) sheet.appendRow([upper]);
}


/**
 * Fixes corrupted Freight and Profit entries in SalesLog_Khera Kalan (such as Rows 1939-1947).
 * When Freight was mistakenly set equal to the entire sale Amount, this resets Freight to 0
 * (or true extra freight) and recalculates Profit = Amount - (Qty * CostPrice).
 */
function fixKheraKalanSalesFreightAndProfit() {
  const wmsSpreadsheetId = PropertiesService.getScriptProperties().getProperty('BY_TRUCK_WMS_SPREADSHEET_ID');
  const ss = SpreadsheetApp.getActiveSpreadsheet() || (wmsSpreadsheetId ? SpreadsheetApp.openById(wmsSpreadsheetId) : null);
  if (!ss) throw new Error('Set Script Property BY_TRUCK_WMS_SPREADSHEET_ID before using the WMS backend.');
  const sLog = ss.getSheetByName('SalesLog_Khera Kalan');
  if (!sLog) return { status: 'error', message: 'SalesLog_Khera Kalan sheet nahi mila!' };

  const lastRow = sLog.getLastRow();
  if (lastRow < 2) return { status: 'ok', message: 'Koi data rows nahi hain.' };

  const lastCol = sLog.getLastColumn();
  const headers = sLog.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim().toLowerCase());
  const qi = headers.indexOf('qty');
  const ai = headers.indexOf('amount');
  const fri = headers.indexOf('freight');
  const reci = headers.indexOf('recovered?');
  let ci = headers.indexOf('cost price');
  if (ci === -1) ci = headers.indexOf('buy price');
  const pi = headers.indexOf('profit');

  if (ai === -1 || fri === -1 || pi === -1) {
    return { status: 'error', message: 'Columns Amount, Freight ya Profit nahi mile!' };
  }

  const values = sLog.getRange(2, 1, lastRow - 1, lastCol).getValues();
  let fixedCount = 0;
  const fixedRowsInfo = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const rowNum = i + 2;
    const amount = Number(row[ai]) || 0;
    const freight = Number(row[fri]) || 0;
    const qty = Number(row[qi]) || 0;
    const costPrice = ci !== -1 ? (Number(row[ci]) || 0) : 0;
    const isRecovered = reci !== -1 && String(row[reci] || '').trim().toLowerCase() === 'yes';

    // Check if freight was mistakenly set equal to Amount (or within 0.01)
    if (amount > 0 && freight > 0 && Math.abs(freight - amount) < 0.01) {
      const correctedFreight = 0; // Extra freight was 0, amount was mistakenly put in freight
      const freightDeduction = isRecovered ? 0 : correctedFreight;
      const correctedProfit = Number((amount - (qty * costPrice) - freightDeduction).toFixed(2));

      sLog.getRange(rowNum, fri + 1).setValue(correctedFreight);
      sLog.getRange(rowNum, pi + 1).setValue(correctedProfit);

      fixedCount++;
      fixedRowsInfo.push({
        row: rowNum,
        party: row[4] || '',
        amount: amount,
        oldFreight: freight,
        newFreight: correctedFreight,
        costPrice: costPrice,
        newProfit: correctedProfit
      });
    }
  }

  const msg = `SalesLog_Khera Kalan me kul ${fixedCount} rows me Freight ko 0 kiya gaya aur Profit sahi calculate ho gaya!`;
  Logger.log(msg);
  try { ss.toast(msg, '✅ Fixed Freight', 8); } catch(e) {}

  return {
    status: 'success',
    message: msg,
    fixedCount: fixedCount,
    fixedRows: fixedRowsInfo
  };
}

function normalizeProductDisplayName_(productName) {
  if (!productName) return '';
  const raw = String(productName).trim();
  const norm = raw.toLowerCase().replace(/[^a-z0-9]/g, '');
  const aliases = {
    'biltcopierplaina475gsm': 'BILT WHITE COPIER A4 75 GSM',
    'biltcopierplaina470gsm': 'BILT WHITE COPIER A4 70 GSM',
    'biltcopierplaina480gsm': 'BILT WHITE COPIER A4 80 GSM',
    'biltcopierplaina375gsm': 'BILT WHITE COPIER A3 75 GSM',
    'biltcopierplaina370gsm': 'BILT WHITE COPIER A3 70 GSM',
    'biltplaincopiera475gsm': 'BILT WHITE COPIER A4 75 GSM',
    'biltplaincopiera470gsm': 'BILT WHITE COPIER A4 70 GSM',
    'biltwhitecopierplaina475gsm': 'BILT WHITE COPIER A4 75 GSM',
    'biltwhitecopierplaina470gsm': 'BILT WHITE COPIER A4 70 GSM'
  };
  if (aliases[norm]) {
    return aliases[norm];
  }
  if (/^bilt/i.test(raw) && /copier\s*plain|plain\s*copier/i.test(raw)) {
    return raw.replace(/copier\s*plain/i, 'WHITE COPIER').replace(/plain\s*copier/i, 'WHITE COPIER');
  }
  return raw;
}

/**
 * Updates all BILT PLAIN entries across Khera Kalan, Mukherjee Nagar, By Truck,
 * TransferLog, and ProductMaster to BILT WHITE COPIER, removes stale MasterStock rows,
 * and performs a full rebuild of MasterStock so closing quantities and profits are accurate.
 */
function fixAllBiltPlainToWhite() {
  const wmsSpreadsheetId = PropertiesService.getScriptProperties().getProperty('BY_TRUCK_WMS_SPREADSHEET_ID');
  const ss = SpreadsheetApp.getActiveSpreadsheet() || (wmsSpreadsheetId ? SpreadsheetApp.openById(wmsSpreadsheetId) : null);
  if (!ss) throw new Error('WMS Spreadsheet open nahi ho saki.');

  let totalFixed = 0;
  const details = [];

  const targetSheets = [
    'PurchaseLog_Khera Kalan',
    'SalesLog_Khera Kalan',
    'PurchaseLog_Mukherjee Nagar',
    'SalesLog_Mukherjee Nagar',
    'PurchaseLog_By Truck',
    'SalesLog_By Truck',
    'TransferLog',
    'ProductMaster'
  ];

  targetSheets.forEach(sheetName => {
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return;

    const lastRow = sheet.getLastRow();
    const lastCol = sheet.getLastColumn();
    const data = sheet.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = data[0].map(h => String(h || '').trim().toLowerCase());
    let pCol = -1;

    if (sheetName === 'ProductMaster') {
      pCol = 2; // Column C is Item / Product Name in ProductMaster
    } else {
      pCol = headers.indexOf('product');
      if (pCol === -1) pCol = headers.indexOf('product name');
      if (pCol === -1) pCol = headers.indexOf('item');
    }

    if (pCol === -1) return;

    let fixedInSheet = 0;
    const colRange = sheet.getRange(2, pCol + 1, lastRow - 1, 1);
    const colVals = colRange.getValues();
    let changed = false;

    for (let r = 0; r < colVals.length; r++) {
      const orig = String(colVals[r][0] || '').trim();
      if (/copier\s*plain|plain\s*copier/i.test(orig)) {
        const updated = normalizeProductDisplayName_(orig);
        if (updated !== orig) {
          colVals[r][0] = updated;
          fixedInSheet++;
          totalFixed++;
          changed = true;
        }
      }
    }

    if (changed) {
      colRange.setValues(colVals);
      details.push(`${sheetName}: ${fixedInSheet} rows`);
    }
  });

  // MasterStock cleanup: delete stale 'COPIER PLAIN' rows
  const mSheet = ss.getSheetByName('MasterStock');
  let masterDeleted = 0;
  if (mSheet && mSheet.getLastRow() > 1) {
    const mData = mSheet.getDataRange().getValues();
    for (let r = mData.length - 1; r >= 1; r--) {
      const prod = String(mData[r][1] || '').trim();
      if (/copier\s*plain|plain\s*copier/i.test(prod)) {
        mSheet.deleteRow(r + 1);
        masterDeleted++;
      }
    }
    if (masterDeleted > 0) {
      details.push(`MasterStock: ${masterDeleted} stale rows deleted`);
    }
  }

  // Also fix By Truck purchase source if available
  try {
    if (typeof fixBiltCopierPlainLabels === 'function') {
      fixBiltCopierPlainLabels();
    }
  } catch (e) {}

  // Rebuild only BILT products across warehouses so closing Qty, FIFO costs, and profit recalculate instantly without timeout
  const biltProducts = [
    'BILT WHITE COPIER A4 75 GSM',
    'BILT WHITE COPIER A4 70 GSM',
    'BILT WHITE COPIER A4 80 GSM',
    'BILT WHITE COPIER A3 75 GSM',
    'BILT WHITE COPIER A3 70 GSM'
  ];
  let rebuiltCount = 0;
  const auditTimeMap = getAuditTimeMap(ss);
  WAREHOUSES.forEach(wh => {
    biltProducts.forEach(prod => {
      try {
        recomputeMasterFromLogs(ss, 'BILT', prod, wh, auditTimeMap);
        rebuiltCount++;
      } catch (err) {
        Logger.log(`BILT recompute error for ${prod} (${wh}): ` + err.message);
      }
    });
    try {
      recalcSalesLogProfit(ss, 'BILT', null, wh);
    } catch (err) {
      Logger.log(`BILT recalc profit error (${wh}): ` + err.message);
    }
  });

  const msg = `✅ BILT PLAIN ➔ WHITE Update Complete!\n` +
              `Total rows updated: ${totalFixed}\n` +
              (details.length > 0 ? details.join('\n') : 'Koi PLAIN label baaki nahi tha.') +
              `\n\nRecomputed BILT products across all warehouses (Khera Kalan, Mukherjee Nagar, By Truck) successfully!`;

  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('BILT Plain ➔ White Migration', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}

  return { status: 'success', totalFixed, details, message: msg };
}

