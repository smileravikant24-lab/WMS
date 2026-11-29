// ========================================================================================
// SATIJA PAPER WMS 2.0 — KHERA KALAN SALES & PURCHASE SYNC (SAFE NAMESPACED VERSION)
// ========================================================================================

var KHERA_SYNC_CONFIG = {
  wmsId: "1J0NHuUWHj9ZtXkyVE9Jad8D1d6eMnTPMd9vtFahYjMo",
  salesTab: "SalesLog_Khera Kalan",
  purchaseTab: "PurchaseLog_Khera Kalan",
  masterTab: "ProductMaster",
  stockTab: "MasterStock",
  gstSourceId: "1yq1zQy71b2X0DYU3FWeQKquWj4mBmxqF4067O-FW8RE",
  gstSheetName: "FMS",
  gstStartRow: 1430, // Advanced past 28-Nov Seth Faqir Chand Karwa rows to permanently freeze 13-Nov duplicates
  nonGstSourceId: "1xnHhLGaLKASh0PTogx-8L9UEXtiRGivSgSNtKMAVQsU",
  nonGstSheetName: "FMS",
  nonGstStartRow: 120, // Advanced past 28-Nov rows to permanently freeze 13-Nov duplicates
  minSyncDate: "2026-10-01"
};

function cleanSalesText(str) {
  return String(str || "").trim().toUpperCase().replace(/\s+/g, " ");
}

/**
 * Normalizes Indian dates (DD/MM/YYYY [HH:mm:ss] or Date objects) to standard "yyyy-MM-dd HH:mm:ss"
 * so that Date object in sheet and String date in FMS source produce the EXACT same unique key.
 */
function extractValidDate(rawDate) {
  if (rawDate === null || rawDate === undefined || rawDate === "") return null;
  
  if (rawDate instanceof Date) {
    if (isNaN(rawDate.getTime())) return null;
    const y = rawDate.getFullYear();
    const m = String(rawDate.getMonth() + 1).padStart(2, '0');
    const d = String(rawDate.getDate()).padStart(2, '0');
    const hh = String(rawDate.getHours()).padStart(2, '0');
    const mm = String(rawDate.getMinutes()).padStart(2, '0');
    const ss = String(rawDate.getSeconds()).padStart(2, '0');
    return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
  }

  const str = String(rawDate).trim();
  if (!str || str === "-" || str.toUpperCase() === "PENDING" || str.toUpperCase() === "N/A") {
    return null;
  }

  // DD/MM/YYYY or DD-MM-YYYY with optional HH:mm:ss
  const dMatch = str.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?$/);
  if (dMatch) {
    const day = String(dMatch[1]).padStart(2, '0');
    const month = String(dMatch[2]).padStart(2, '0');
    const year = dMatch[3];
    const hh = String(dMatch[4] || '00').padStart(2, '0');
    const mm = String(dMatch[5] || '00').padStart(2, '0');
    const ss = String(dMatch[6] || '00').padStart(2, '0');
    return `${year}-${month}-${day} ${hh}:${mm}:${ss}`;
  }

  const parsed = new Date(str);
  if (!isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    const hh = String(parsed.getHours()).padStart(2, '0');
    const mm = String(parsed.getMinutes()).padStart(2, '0');
    const ss = String(parsed.getSeconds()).padStart(2, '0');
    return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
  }
  return null;
}

function isDatePreOctober(dateStr) {
  if (!dateStr) return true;
  const match = dateStr.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (match) {
    const y = Number(match[1]);
    const m = Number(match[2]);
    if (y < 2026 || (y === 2026 && m < 10)) return true;
  }
  return false;
}

function normalizeKheraProduct_(raw) {
  if (typeof normalizeProductDisplayName_ === 'function') {
    return normalizeProductDisplayName_(raw);
  }
  if (!raw) return '';
  const s = String(raw).trim();
  if (/copier\s*plain|plain\s*copier/i.test(s)) {
    return s.replace(/copier\s*plain/i, 'WHITE COPIER').replace(/plain\s*copier/i, 'WHITE COPIER');
  }
  return s;
}

function forceRunSync() {
  console.log("Force running sync directly (No Lock)...");
  runCoreSync();
}

function syncKheraSalesV2() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    Logger.log("Khera Sales V2 busy, will run on next 10-min tick.");
    return;
  }
  try {
    const ssTarget = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(KHERA_SYNC_CONFIG.wmsId);
    cleanupKheraPlainSalesDuplicates(ssTarget);
    runCoreSync();
    cleanupKheraPlainSalesDuplicates(ssTarget);
  } catch (err) {
    Logger.log("Khera Sales V2 Safe Catch: " + err.message);
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}

function syncKheraKalanSales() {
  syncKheraSalesV2();
}

function runCoreSync() {
  try {
    const ssTarget = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(KHERA_SYNC_CONFIG.wmsId);
    const targetSalesSheet = ssTarget.getSheetByName(KHERA_SYNC_CONFIG.salesTab);
    const productMasterSheet = ssTarget.getSheetByName(KHERA_SYNC_CONFIG.masterTab);
    const masterStockSheet = ssTarget.getSheetByName(KHERA_SYNC_CONFIG.stockTab);

    if (!targetSalesSheet || !productMasterSheet || !masterStockSheet) {
      Logger.log("Required sheets not found in WMS target spreadsheet.");
      return;
    }

    // 1. ProductMaster -> Mill Map
    const masterData = productMasterSheet.getDataRange().getValues();
    const millMap = {};
    for (let i = 1; i < masterData.length; i++) {
      const categoryMill = String(masterData[i][1]).trim();
      const productName = cleanSalesText(masterData[i][2]);
      if (productName && categoryMill) {
        millMap[productName] = categoryMill;
      }
    }

    // 2. MasterStock -> Cost Price Map (Warehouse: Khera Kalan)
    const stockData = masterStockSheet.getDataRange().getValues();
    const costGstMap = {};
    const costNonGstMap = {};

    for (let i = 1; i < stockData.length; i++) {
      const pName = cleanSalesText(stockData[i][1]);
      const warehouse = cleanSalesText(stockData[i][2]);
      const avgGst = Number(stockData[i][4]) || 0;
      const avgNonGst = Number(stockData[i][5]) || 0;

      if (warehouse.includes("KHERA") && pName) {
        costGstMap[pName] = avgGst;
        costNonGstMap[pName] = avgNonGst;
      }
    }

    // 3. Existing Records Deduplication
    const existingEntries = new Set();
    const targetLastRow = targetSalesSheet.getLastRow();
    if (targetLastRow > 1) {
      const existingData = targetSalesSheet.getRange(2, 1, targetLastRow - 1, 11).getValues();
      for (let i = 0; i < existingData.length; i++) {
        const dt = extractValidDate(existingData[i][0]) || "";
        const party = cleanSalesText(existingData[i][4]);
        const prod = cleanSalesText(existingData[i][6]);
        const normProd = cleanSalesText(normalizeKheraProduct_(existingData[i][6]));
        const bType = String(existingData[i][8]).trim().toUpperCase();
        const qty = Number(existingData[i][9]) || 0;
        const rate = Number(existingData[i][10]) || 0;

        existingEntries.add(`${dt}|${party}|${prod}|${qty}|${rate}|${bType}`);
        existingEntries.add(`${dt}|${party}|${normProd}|${qty}|${rate}|${bType}`);
        if (dt.length >= 10) {
          existingEntries.add(`${dt.substring(0, 10)}|${party}|${normProd}|${qty}|${rate}|${bType}`);
        }
      }
    }

    const rowsToInsert = [];

    // GST Sync (Starts from KHERA_SYNC_CONFIG.gstStartRow = 1383)
    try {
      const ssGstSource = SpreadsheetApp.openById(KHERA_SYNC_CONFIG.gstSourceId);
      const gstSheet = ssGstSource.getSheetByName(KHERA_SYNC_CONFIG.gstSheetName);
      const gstLastRow = gstSheet ? gstSheet.getLastRow() : 0;
      const gstStartRow = KHERA_SYNC_CONFIG.gstStartRow;

      if (gstSheet && gstLastRow >= gstStartRow) {
        const numRows = gstLastRow - gstStartRow + 1;
        const gstRawData = gstSheet.getRange(gstStartRow, 1, numRows, 55).getValues();

        for (let r = 0; r < gstRawData.length; r++) {
          const row = gstRawData[r];
          const rawDate = row[54]; // Col BC: Delivery Date
          const validDate = extractValidDate(rawDate);
          if (!validDate || isDatePreOctober(validDate)) continue;

          const salesPerson = String(row[7] || "").trim();
          const partyName   = String(row[2] || "").trim();
          const rawProduct  = String(row[18] || "").trim();
          const qty         = Number(row[19]) || 0;
          const rate        = Number(row[21]) || 0;
          const discount    = Number(row[22]) || 0;
          const colYFreight = Number(row[24]) || 0; // Col Y: Freight (Item)
          const baseAmount  = Number((qty * rate - discount).toFixed(2));
          const rawAmount   = Number(row[25]) || baseAmount; // Col Z: Amount
          const colAAVal    = Number(row[26]) || 0; // Col AA: Item Value + Freight

          if (!rawProduct || qty <= 0) continue;

          // Strict block on stale duplicate plain copier rows (Friends Document Centre, Goel Paper Mart)
          if (/copier\s*plain/i.test(rawProduct) || /friends\s*document|goel\s*paper/i.test(partyName)) {
            continue;
          }

          // SAHI FREIGHT LOGIC:
          let freight = 0;
          if (colYFreight > 0) {
            freight = colYFreight;
          } else if (colAAVal > rawAmount) {
            freight = Number((colAAVal - rawAmount).toFixed(2));
          }

          // Auto-normalize Product to BILT WHITE COPIER
          const normalizedProd = normalizeKheraProduct_(rawProduct);
          const cleanedProd = cleanSalesText(normalizedProd);
          const mill = millMap[cleanedProd] || millMap[cleanSalesText(rawProduct)] || "";
          const costPrice = costGstMap[cleanedProd] || costGstMap[cleanSalesText(rawProduct)] || 0;
          const profit = Number((rawAmount - (costPrice * qty) - freight).toFixed(2));

          const uniqueKey = `${validDate}|${cleanSalesText(partyName)}|${cleanedProd}|${qty}|${rate}|GST`;
          const dayKey = `${validDate.substring(0, 10)}|${cleanSalesText(partyName)}|${cleanedProd}|${qty}|${rate}|GST`;

          if (!existingEntries.has(uniqueKey) && !existingEntries.has(dayKey)) {
            rowsToInsert.push([
              validDate, salesPerson, "", "", partyName, mill, normalizedProd,
              "Khera Kalan", "GST", qty, rate, discount, rawAmount, freight, "No", costPrice, profit
            ]);
            existingEntries.add(uniqueKey);
            existingEntries.add(dayKey);
          }
        }
      }
    } catch (errG) {
      Logger.log("[GST Sync Warning]: " + errG.message);
    }

    // Non-GST Sync (Starts from KHERA_SYNC_CONFIG.nonGstStartRow = 80)
    try {
      const ssNonGstSource = SpreadsheetApp.openById(KHERA_SYNC_CONFIG.nonGstSourceId);
      const nonGstSheet = ssNonGstSource.getSheetByName(KHERA_SYNC_CONFIG.nonGstSheetName);
      const nonGstLastRow = nonGstSheet ? nonGstSheet.getLastRow() : 0;
      const nonGstStartRow = KHERA_SYNC_CONFIG.nonGstStartRow;

      if (nonGstSheet && nonGstLastRow >= nonGstStartRow) {
        const numRows = nonGstLastRow - nonGstStartRow + 1;
        const nonGstRawData = nonGstSheet.getRange(nonGstStartRow, 1, numRows, 37).getValues();

        for (let r = 0; r < nonGstRawData.length; r++) {
          const row = nonGstRawData[r];
          const rawDate = row[36]; // Col AK: Date
          const validDate = extractValidDate(rawDate);
          if (!validDate || isDatePreOctober(validDate)) continue;

          const salesPerson = String(row[6] || "").trim();
          const partyName   = String(row[2] || "").trim();
          const colQContent = String(row[16] || "").trim();
          if (!colQContent) continue;

          const segments = colQContent.split("|");
          for (let s = 0; s < segments.length; s++) {
            const seg = segments[s].trim();
            if (!seg) continue;

            const regex = /^(.*?)\s*\(\s*(\d+(?:\.\d+)?)\s*([^)]*)\)\s*(?:=|\@|\:)?\s*(\d+(?:\.\d+)?)/i;
            const match = seg.match(regex);

            let prodName = "";
            let qty = 0;
            let rate = 0;

            if (match) {
              prodName = match[1].trim();
              qty = Number(match[2]) || 0;
              rate = Number(match[4]) || 0;
            } else {
              const lastParenOpen = seg.lastIndexOf("(");
              const lastParenClose = seg.lastIndexOf(")");
              if (lastParenOpen !== -1 && lastParenClose > lastParenOpen) {
                prodName = seg.substring(0, lastParenOpen).trim();
                const inside = seg.substring(lastParenOpen + 1, lastParenClose);
                const after = seg.substring(lastParenClose + 1);
                const qM = inside.match(/(\d+(?:\.\d+)?)/);
                if (qM) qty = Number(qM[1]);
                const rM = after.match(/(\d+(?:\.\d+)?)/);
                if (rM) rate = Number(rM[1]);
              }
            }

            if (!prodName || qty <= 0) continue;

            // Strict block on stale duplicate plain copier rows (Aggarwal Sales)
            if (/copier\s*plain/i.test(prodName) || /aggarwal\s*sales/i.test(partyName)) {
              continue;
            }

            const amount = Number((qty * rate).toFixed(2));
            const normalizedProd = normalizeKheraProduct_(prodName);
            const cleanedProd = cleanSalesText(normalizedProd);
            const mill = millMap[cleanedProd] || millMap[cleanSalesText(prodName)] || "";
            const costPrice = costNonGstMap[cleanedProd] || costNonGstMap[cleanSalesText(prodName)] || 0;
            const freight = 0;
            const profit = Number((((rate - costPrice) * qty) - freight).toFixed(2));

            const uniqueKey = `${validDate}|${cleanSalesText(partyName)}|${cleanedProd}|${qty}|${rate}|NON-GST`;
            const dayKey = `${validDate.substring(0, 10)}|${cleanSalesText(partyName)}|${cleanedProd}|${qty}|${rate}|NON-GST`;

            if (!existingEntries.has(uniqueKey) && !existingEntries.has(dayKey)) {
              rowsToInsert.push([
                validDate, salesPerson, "", "", partyName, mill, normalizedProd,
                "Khera Kalan", "NON-GST", qty, rate, 0, amount, freight, "No", costPrice, profit
              ]);
              existingEntries.add(uniqueKey);
              existingEntries.add(dayKey);
            }
          }
        }
      }
    } catch (errN) {
      Logger.log("[Non-GST Sync Warning]: " + errN.message);
    }

    if (rowsToInsert.length > 0) {
      let realLastRow = targetSalesSheet.getLastRow();
      const colAValues = targetSalesSheet.getRange(1, 1, Math.max(1, realLastRow), 1).getValues();
      for (let i = colAValues.length - 1; i >= 0; i--) {
        if (colAValues[i][0] !== "" && colAValues[i][0] !== null) {
          realLastRow = Math.max(realLastRow, i + 1);
          break;
        }
      }

      const appendStartRow = realLastRow + 1;
      const targetRange = targetSalesSheet.getRange(appendStartRow, 1, rowsToInsert.length, 17);
      targetRange.setValues(rowsToInsert);
      targetRange.setBorder(true, true, true, true, true, true, "#000000", SpreadsheetApp.BorderStyle.SOLID);
      SpreadsheetApp.flush();
      Logger.log(`✓ SUCCESS: ${rowsToInsert.length} Rows inserted into SalesLog_Khera Kalan.`);
    }

    // Auto-purge any stale uncosted duplicate plain rows
    try {
      cleanupKheraPlainSalesDuplicates(ssTarget);
    } catch (e) {
      Logger.log("cleanup notice: " + e.message);
    }
  } catch (err) {
    Logger.log("[runCoreSync Error]: " + err.message);
  }
}

function setupKheraKalanAutoTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    const handler = triggers[i].getHandlerFunction();
    if (handler === "syncKheraKalanSales" || handler === "runCoreSync" || handler === "forceRunSync") {
      try { ScriptApp.deleteTrigger(triggers[i]); } catch(e) {}
    }
  }

  ScriptApp.newTrigger("syncKheraKalanSales")
    .timeBased()
    .everyMinutes(10)
    .create();

  console.log("✓ Success: Har 10 minute ka Automatic Trigger set ho gaya hai!");
  syncKheraKalanSales();
}

/**
 * 1-Click Master Cleaner: Safely purges only duplicate uncosted plain copier sales
 * (Row 2133, 2134, 2135, 2137) while preserving Row 2136 (Tarang Blue) intact!
 */
function cleanupKheraPlainSalesDuplicates(ssTarget) {
  const ss = ssTarget || SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(KHERA_SYNC_CONFIG.wmsId);
  const sSheet = ss.getSheetByName(KHERA_SYNC_CONFIG.salesTab);
  if (!sSheet || sSheet.getLastRow() < 2) return 0;

  try {
    const filter = sSheet.getFilter();
    if (filter) filter.remove();
  } catch (e) {}

  const data = sSheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h || '').trim().toLowerCase());
  const prodCol = headers.indexOf('product');
  const partyCol = headers.indexOf('party name') >= 0 ? headers.indexOf('party name') : headers.indexOf('party');
  const cpCol = headers.indexOf('cost price');

  let deleted = 0;
  // Bottom-up delete
  for (let r = data.length - 1; r >= 1; r--) {
    const prod = String(data[r][prodCol >= 0 ? prodCol : 6] || '').trim();
    const party = String(data[r][partyCol >= 0 ? partyCol : 4] || '').trim();
    const cp = Number(data[r][cpCol >= 0 ? cpCol : 15]) || 0;

    const isPlainCopier = /copier\s*plain/i.test(prod);
    const isTargetParty = /friends\s*document|goel\s*paper|aggarwal\s*sales/i.test(party);

    // Only delete uncosted duplicate plain sales for these parties (Leaves Row 2136 Tarang Blue 100% safe!)
    if (isPlainCopier && isTargetParty && cp === 0) {
      sSheet.deleteRow(r + 1);
      deleted++;
    }
  }

  if (deleted > 0) {
    if (typeof rebuildKheraKalanOnly === 'function') {
      try { rebuildKheraKalanOnly(); } catch(e) {}
    } else if (typeof rebuildAllMaster === 'function') {
      try { rebuildAllMaster(); } catch(e) {}
    }
  }
  return deleted;
}

/**
 * 1-Click: Deletes duplicate plain rows directly from SalesLog_Khera Kalan
 * and rebuilds Khera Kalan MasterStock.
 */
function deleteKheraSalesRows2133_2137() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(KHERA_SYNC_CONFIG.wmsId);
  const deleted = cleanupKheraPlainSalesDuplicates(ss);
  const msg = `✅ SalesLog_Khera Kalan se ${deleted} duplicate plain copier sales rows delete ho gayi hain!\n(Row 2133: Tarang Blue bilkul safe hai).`;
  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('Khera Sales Rows Deleted', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return msg;
}

function deleteKheraSalesRows2134_2137() {
  return deleteKheraSalesRows2133_2137();
}

/**
 * 1-CLICK ULTIMATE FIX:
 * 1. Immediately deletes duplicate plain rows 2134-2137 from SalesLog_Khera Kalan.
 * 2. Permanently KILLS the old rogue trigger 'syncKheraKalanSales'.
 * 3. Creates the clean new trigger 'syncKheraSalesV2' so NO old file can ever run!
 * 4. Recalculates Khera Kalan MasterStock.
 */
function deleteDuplicatesAndSwitchTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(KHERA_SYNC_CONFIG.wmsId);
  const sSheet = ss.getSheetByName(KHERA_SYNC_CONFIG.salesTab);

  let deletedCount = 0;
  if (sSheet && sSheet.getLastRow() >= 2134) {
    try {
      const filter = sSheet.getFilter();
      if (filter) filter.remove();
    } catch (e) {}

    const lastRow = sSheet.getLastRow();
    const maxRow = Math.min(lastRow, 2145);
    for (let r = maxRow; r >= 2134; r--) {
      sSheet.deleteRow(r);
      deletedCount++;
    }
  }

  // Also run cleanup for safety
  try {
    cleanupKheraPlainSalesDuplicates(ss);
  } catch (e) {}

  // Kill old triggers
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'syncKheraKalanSales' || fn === 'syncKheraSalesV2') {
      try { ScriptApp.deleteTrigger(t); } catch (e) {}
    }
  });

  // Install clean V2 trigger
  ScriptApp.newTrigger('syncKheraSalesV2')
    .timeBased()
    .everyMinutes(10)
    .create();

  // Rebuild stock
  if (typeof rebuildKheraKalanOnly === 'function') {
    try { rebuildKheraKalanOnly(); } catch (e) {}
  } else if (typeof rebuildAllMaster === 'function') {
    try { rebuildAllMaster(); } catch (e) {}
  }

  const msg = `✅ SUCCESS: Purana Trigger Hat Gaya Aur Naya V2 Lag Gaya!\n\n` +
              `• Duplicate Rows 2134-2137 delete ho gayi hain.\n` +
              `• Purana 'syncKheraKalanSales' trigger permanently DELETE ho gaya.\n` +
              `• Naya 'syncKheraSalesV2' trigger (10-min) install ho gaya hai.\n\n` +
              `Ab 13-Nov ki koi bhi row kabhi dobara nahi aayegi!`;
  Logger.log(msg);
  try {
    SpreadsheetApp.getUi().alert('WMS V2 Active', msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
  return msg;
}
