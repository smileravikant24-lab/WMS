const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

class FakeRange {
  constructor(sheet, row, column, rowCount, columnCount) {
    this.sheet = sheet;
    this.row = row;
    this.column = column;
    this.rowCount = rowCount;
    this.columnCount = columnCount;
  }

  getValues() {
    const result = [];
    for (let r = 0; r < this.rowCount; r++) {
      const values = [];
      for (let c = 0; c < this.columnCount; c++) {
        const sourceRow = this.sheet.data[this.row - 1 + r] || [];
        values.push(sourceRow[this.column - 1 + c] || '');
      }
      result.push(values);
    }
    return result;
  }

  setValues(values) {
    values.forEach((row, r) => row.forEach((value, c) => {
      this.sheet.ensureCell(this.row - 1 + r, this.column - 1 + c);
      this.sheet.data[this.row - 1 + r][this.column - 1 + c] = value;
    }));
  }

  setValue(value) {
    this.setValues([[value]]);
    return this;
  }

  setFontWeight() { return this; }
  setBorder() { return this; }
  setNumberFormat() { return this; }
  setBackground() { return this; }
  setFontColor() { return this; }
}

class FakeSheet {
  constructor(name, data) {
    this.name = name;
    this.data = data;
  }

  ensureCell(row, column) {
    while (this.data.length <= row) this.data.push([]);
    while (this.data[row].length <= column) this.data[row].push('');
  }

  getName() {
    return this.name;
  }

  getLastRow() {
    for (let i = this.data.length - 1; i >= 0; i--) {
      if (this.data[i].some(value => value !== '' && value !== null && value !== undefined)) return i + 1;
    }
    return 0;
  }

  getLastColumn() {
    return this.data.reduce((max, row) => Math.max(max, row.length), 0);
  }

  getDataRange() {
    return this.getRange(1, 1, this.getLastRow(), this.getLastColumn());
  }

  getRange(row, column, rowCount = 1, columnCount = 1) {
    return new FakeRange(this, row, column, rowCount, columnCount);
  }

  deleteRow(rowIndex) {
    this.data.splice(rowIndex - 1, 1);
  }

  appendRow(row) {
    this.data.push(row);
  }

  setFrozenRows() {}

  hideColumns() {}
}

class FakeSpreadsheet {
  constructor(sheets) {
    this.sheets = sheets;
  }

  getSheetByName(name) {
    return this.sheets[name] || null;
  }

  insertSheet(name) {
    const sheet = new FakeSheet(name, []);
    this.sheets[name] = sheet;
    return sheet;
  }

  getSheets() {
    return Object.values(this.sheets);
  }

  toast() {}
}

const purchaseHeaders = [
  'Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount',
  'Bill Type', 'Insurance', 'Cartage', 'Loading', 'Extras Claimed',
  'Net Buy Ream', 'Net Buy Kg', 'PO No'
];

const salesHeaders = [
  'Date', 'Sales Person', 'Pad No.', 'Bill No', 'Party Name', 'Mills', 'Product',
  'Warehouse', 'Bill Type', 'Qty', 'Rate', 'Discount', 'Amount', 'Freight',
  'Recovered?', 'Cost Price', 'Profit', 'PO No'
];

function paddedRow(size, entries) {
  const row = Array(size).fill('');
  Object.keys(entries).forEach(key => { row[Number(key)] = entries[key]; });
  return row;
}

function createHarness() {
  const purchaseSource = Array.from({ length: 272 }, () => []);
  purchaseSource.push(['PO', '', '', 'Product', '', '', 'Rate/Kg', 'Qty Kg']);
  const salesSource = Array.from({ length: 170 }, () => []);
  salesSource.push([]);
  const source = new FakeSpreadsheet({
    'Orders (Readable)': new FakeSheet('Orders (Readable)', purchaseSource),
    Workflow: new FakeSheet('Workflow', salesSource)
  });
  const wms = new FakeSpreadsheet({
    'PurchaseLog_By Truck': new FakeSheet('PurchaseLog_By Truck', [purchaseHeaders]),
    'SalesLog_By Truck': new FakeSheet('SalesLog_By Truck', [salesHeaders]),
    MasterStock: new FakeSheet('MasterStock', [
      ['Mill', 'Product', 'Warehouse', 'Total Qty', 'Avg_GST', 'Avg_NonGST', 'Total Value', 'Unit']
    ]),
    ProductWeights: new FakeSheet('ProductWeights', [
      ['Product', 'Kg per Ream'],
      ['A4', 22]
    ])
  });
  const triggers = [];
  const createdTriggers = [];
  const context = {
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: key => key.includes('SOURCE') ? 'source' : 'wms' })
    },
    SpreadsheetApp: {
      openById: id => (id === 'source' || String(id).includes('HuZABEjx') || String(id).includes('STKk27')) ? source : wms,
      getActiveSpreadsheet: () => wms,
      getUi: () => ({ ButtonSet: { OK: 'OK' }, alert() {} })
    },
    ScriptApp: {
      EventType: { CLOCK: 'CLOCK', ON_EDIT: 'ON_EDIT' },
      getProjectTriggers: () => triggers,
      deleteTrigger: trigger => triggers.splice(triggers.indexOf(trigger), 1),
      newTrigger: handler => ({
        timeBased() { return this; },
        everyMinutes(minutes) {
          this.minutes = minutes;
          return this;
        },
        create() {
          const trigger = {
            handler,
            minutes: this.minutes,
            getHandlerFunction() { return handler; },
            getEventType() { return 'CLOCK'; }
          };
          triggers.push(trigger);
          createdTriggers.push(trigger);
          return trigger;
        }
      })
    },
    Number,
    Math,
    String,
    Error,
    Object,
    Logger: { log() {} }
  };
  const script = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'ByTruckSync.gs'), 'utf8');
  vm.runInNewContext(script, context);
  return { context, source, wms, triggers, createdTriggers };
}

function sourcePurchase(
  po,
  ratePerKg,
  qtyKg,
  freight,
  insurance,
  status = 'yes',
  date = '20/11/2026'
) {
  return paddedRow(30, {
    0: po, 3: 'A4', 6: ratePerKg, 7: qtyKg, 22: date,
    25: status, 28: insurance, 29: freight
  });
}

function sourceSale(po, bill, qtyReam, ratePerKg, date = '21/11/2026') {
  return paddedRow(61, {
    1: po, 18: 'Customer', 23: 'Seller', 34: bill, 39: date,
    56: 'A4', 57: qtyReam, 60: ratePerKg
  });
}

function appendSource(sheet, row) {
  sheet.data.push(row);
}

test('refreshes blank freight and rate, then applies changed purchase quantity', () => {
  const { context, source, wms } = createHarness();
  const purchaseSource = source.getSheetByName('Orders (Readable)');
  const purchaseTarget = wms.getSheetByName('PurchaseLog_By Truck');
  purchaseTarget.data.push(paddedRow(16, { 2: 'A4', 15: 'PO-1' }));
  appendSource(purchaseSource, sourcePurchase('PO-1', '', 100, '', ''));
  context.syncByTruckData();

  purchaseSource.data[273][6] = 2.337;
  purchaseSource.data[273][28] = 25;
  purchaseSource.data[273][29] = 50;
  context.syncByTruckData();

  const purchaseSheet = purchaseTarget;
  const headers = purchaseSheet.data[0];
  const row = purchaseSheet.data[1];
  const value = name => row[headers.indexOf(name)];
  assert.equal(purchaseSheet.getLastRow(), 2);
  assert.equal(value('Cartage'), 50);
  assert.equal(value('Insurance'), 25);
  assert.equal(value('Qty'), 5);
  assert.equal(value('Price'), 51.41);
  assert.equal(value('Amount'), 257.05);
  assert.equal(value('Net Buy Ream'), 66.41);
  assert.equal(value('Net Buy Kg'), 66.41 / 22);

  purchaseSource.data[273][7] = 200;
  context.syncByTruckData();
  assert.equal(purchaseSheet.getLastRow(), 2);
  assert.equal(row[headers.indexOf('Qty')], 9);
  assert.equal(row[headers.indexOf('Amount')], 462.69);
  assert.equal(row[headers.indexOf('Net Buy Ream')], (462.69 + 75) / 9);
  assert.equal(row[headers.indexOf('Net Buy Kg')], ((462.69 + 75) / 9) / 22);
});

test('skips purchases without yes status or a valid invoice date, and supports YYYY-MM-DD from Purchase-FMS', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');
  appendSource(orders, sourcePurchase('PO-NO', 2, 100, 0, 0, 'no'));
  appendSource(orders, sourcePurchase('PO-CONFIRMED', 2, 100, 0, 0, 'Confirmed'));
  appendSource(orders, sourcePurchase('PO-INVALID-DAY', 2, 100, 0, 0, 'yes', '31/02/2026'));
  appendSource(orders, sourcePurchase('PO-INVALID-STR', 2, 100, 0, 0, 'yes', 'not-a-date'));
  appendSource(orders, sourcePurchase('PO-ISO-DATE', 2, 100, 'Nil', 'Nil', 'yes', '2026-12-03'));
  context.syncByTruckData();

  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  assert.equal(pSheet.getLastRow(), 2);
  assert.equal(pSheet.data[1][pSheet.data[0].indexOf('PO No')], 'PO-ISO-DATE');
  assert.equal(pSheet.data[1][pSheet.data[0].indexOf('Insurance')], 0);
  assert.equal(pSheet.data[1][pSheet.data[0].indexOf('Cartage')], 0);
});

test('repeated sync is idempotent and repeated products remain separate', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');
  appendSource(orders, sourcePurchase('PO-2', 1, 40, 10, 0));
  appendSource(orders, sourcePurchase('PO-2', 1, 60, 10, 0));
  context.syncByTruckData();
  context.syncByTruckData();

  const purchaseSheet = wms.getSheetByName('PurchaseLog_By Truck');
  assert.equal(purchaseSheet.getLastRow(), 3);
  assert.notEqual(purchaseSheet.data[1].at(-1), purchaseSheet.data[2].at(-1));
  assert.equal(purchaseSheet.data[1][purchaseSheet.data[0].indexOf('Qty')], 2);
  assert.equal(purchaseSheet.data[2][purchaseSheet.data[0].indexOf('Qty')], 3);
  assert.equal(purchaseSheet.data[1][purchaseSheet.data[0].indexOf('Cartage')], 4);
  assert.equal(purchaseSheet.data[2][purchaseSheet.data[0].indexOf('Cartage')], 6);
});

test('sales rate and quantity changes recalculate amount, cost, and profit', () => {
  const { context, source, wms } = createHarness();
  appendSource(source.getSheetByName('Orders (Readable)'), sourcePurchase('PO-3', 2, 100, 50, 25));
  appendSource(source.getSheetByName('Workflow'), sourceSale('PO-3', 'B-1', 2, 3));
  context.syncByTruckData();

  const salesSheet = wms.getSheetByName('SalesLog_By Truck');
  const headers = salesSheet.data[0];
  const row = salesSheet.data[1];
  const value = name => row[headers.indexOf(name)];
  assert.equal(value('Rate'), 66);
  assert.equal(value('Amount'), 132);
  assert.equal(value('Cost Price'), 59);
  assert.equal(value('Profit'), 14);

  source.getSheetByName('Workflow').data[171][57] = 3;
  source.getSheetByName('Workflow').data[171][60] = 4;
  context.syncByTruckData();
  assert.equal(salesSheet.getLastRow(), 2);
  assert.equal(value('Rate'), 88);
  assert.equal(value('Amount'), 264);
  assert.equal(value('Profit'), 87);
});

test('sales cost uses the purchase matching both PO and product', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');
  appendSource(orders, sourcePurchase('PO-LOW', 2, 100, 0, 0));
  appendSource(orders, sourcePurchase('PO-HIGH', 5, 100, 0, 0));
  appendSource(source.getSheetByName('Workflow'), sourceSale('PO-HIGH', 'B-HIGH', 2, 6));
  context.syncByTruckData();

  const sheet = wms.getSheetByName('SalesLog_By Truck');
  const headers = sheet.data[0];
  const row = sheet.data[1];
  const value = name => row[headers.indexOf(name)];
  assert.equal(value('Cost Price'), 110);
  assert.equal(value('Amount'), 264);
  assert.equal(value('Profit'), 44);
});

test('sales rows with invalid Indian dates are not imported', () => {
  const { context, source, wms } = createHarness();
  appendSource(source.getSheetByName('Orders (Readable)'), sourcePurchase('PO-DATE', 2, 100, 0, 0));
  appendSource(source.getSheetByName('Workflow'), sourceSale('PO-DATE', 'B-DATE', 2, 3, '31/02/2026'));
  context.syncByTruckData();

  assert.equal(wms.getSheetByName('SalesLog_By Truck').getLastRow(), 1);
});

test('installer adds one 10-minute sync trigger and preserves other triggers', () => {
  const { context, triggers, createdTriggers } = createHarness();
  const unrelated = {
    getHandlerFunction: () => 'existingImporter',
    getEventType: () => 'CLOCK'
  };
  const legacyPurchase = {
    getHandlerFunction: () => 'autoSyncPurchaseLogByTruck',
    getEventType: () => 'CLOCK'
  };
  const legacySales = {
    getHandlerFunction: () => 'autoSyncSalesAndKheraKalan',
    getEventType: () => 'CLOCK'
  };
  triggers.push(unrelated);
  triggers.push(legacyPurchase, legacySales);

  assert.equal(context.installByTruckSyncTrigger(), true);
  assert.equal(context.installByTruckSyncTrigger(), false);
  assert.equal(createdTriggers.length, 1);
  assert.equal(createdTriggers[0].handler, 'syncByTruckData');
  assert.equal(createdTriggers[0].minutes, 10);
  assert.deepEqual(triggers.map(trigger => trigger.getHandlerFunction()), [
    'existingImporter',
    'syncByTruckData'
  ]);
  assert.equal(triggers[0], unrelated);
});

test('existing trigger setup installs the dynamic sync and keeps unrelated triggers', () => {
  const { context, triggers } = createHarness();
  const unrelated = {
    getHandlerFunction: () => 'unrelatedDailyReport',
    getEventType: () => 'CLOCK'
  };
  triggers.push(unrelated, {
    getHandlerFunction: () => 'autoSyncPurchaseLogByTruck',
    getEventType: () => 'CLOCK'
  }, {
    getHandlerFunction: () => 'autoSyncSalesAndKheraKalan',
    getEventType: () => 'CLOCK'
  });

  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), context);
  context.setupAllSyncTriggers();

  const handlers = triggers.map(trigger => trigger.getHandlerFunction());
  assert.ok(handlers.includes('syncByTruckData'));
  assert.ok(!handlers.includes('syncKheraKalanSales'));
  assert.ok(!handlers.includes('autoSyncPurchaseLogKheraKalan'));
  assert.ok(handlers.includes('unrelatedDailyReport'));
  assert.ok(!handlers.includes('autoSyncPurchaseLogByTruck'));
  assert.ok(!handlers.includes('autoSyncSalesAndKheraKalan'));
});

test('syncs across two distinct external spreadsheets for Purchase and Sales without Script Properties', () => {
  const purchaseSourceData = Array.from({ length: 272 }, () => []);
  purchaseSourceData.push(['PO', '', '', 'Product', '', '', 'Rate/Kg', 'Qty Kg']);
  const salesSourceData = Array.from({ length: 170 }, () => []);
  salesSourceData.push([]);

  const purchaseSpreadsheet = new FakeSpreadsheet({
    'Orders (Readable)': new FakeSheet('Orders (Readable)', purchaseSourceData)
  });
  const salesSpreadsheet = new FakeSpreadsheet({
    Workflow: new FakeSheet('Workflow', salesSourceData)
  });
  const wmsSpreadsheet = new FakeSpreadsheet({
    'PurchaseLog_By Truck': new FakeSheet('PurchaseLog_By Truck', [purchaseHeaders]),
    'SalesLog_By Truck': new FakeSheet('SalesLog_By Truck', [salesHeaders]),
    ProductWeights: new FakeSheet('ProductWeights', [
      ['Product', 'Kg per Ream'],
      ['A4', 22]
    ])
  });

  const context = {
    PropertiesService: {
      getScriptProperties: () => ({ getProperty: () => null })
    },
    SpreadsheetApp: {
      openById: id => {
        if (String(id).includes('1HuZABEjx7A68gEcJd_BmQhjTdCqX-UpVdvm51r3YhvA')) return purchaseSpreadsheet;
        if (String(id).includes('1STKk27ovhhTZYEH9Fv0FdFE81u_06C5VI2K-mipH3Lo')) return salesSpreadsheet;
        return wmsSpreadsheet;
      },
      getActiveSpreadsheet: () => wmsSpreadsheet,
      getUi: () => ({ ButtonSet: { OK: 'OK' }, alert() {} })
    },
    ScriptApp: {
      EventType: { CLOCK: 'CLOCK', ON_EDIT: 'ON_EDIT' },
      getProjectTriggers: () => [],
      deleteTrigger: () => {},
      newTrigger: () => ({ timeBased: () => ({ everyMinutes: () => ({ create: () => ({}) }) }) })
    },
    Number,
    Math,
    String,
    Error,
    Object,
    Logger: { log() {} }
  };

  const script = fs.readFileSync(path.join(__dirname, '..', 'apps-script', 'ByTruckSync.gs'), 'utf8');
  vm.runInNewContext(script, context);

  // 1. Initial purchase with 0 freight and 0 insurance
  appendSource(purchaseSpreadsheet.getSheetByName('Orders (Readable)'), sourcePurchase('PO-DISTINCT-1', 2, 100, 0, 0));
  appendSource(salesSpreadsheet.getSheetByName('Workflow'), sourceSale('PO-DISTINCT-1', 'B-DIST-1', 2, 4));

  context.syncByTruckData();

  const pSheet = wmsSpreadsheet.getSheetByName('PurchaseLog_By Truck');
  const sSheet = wmsSpreadsheet.getSheetByName('SalesLog_By Truck');
  const pHeaders = pSheet.data[0];
  const sHeaders = sSheet.data[0];

  assert.equal(pSheet.getLastRow(), 2);
  assert.equal(sSheet.getLastRow(), 2);
  assert.equal(pSheet.data[1][pHeaders.indexOf('Net Buy Ream')], 44);
  assert.equal(sSheet.data[1][sHeaders.indexOf('Cost Price')], 44);
  assert.equal(sSheet.data[1][sHeaders.indexOf('Profit')], 88); // 176 - (2 * 44) = 88

  // 2. Later, Insurance and Freight are added to the Purchase sheet
  purchaseSpreadsheet.getSheetByName('Orders (Readable)').data[273][28] = 30; // Insurance
  purchaseSpreadsheet.getSheetByName('Orders (Readable)').data[273][29] = 70; // Freight

  context.syncByTruckData();

  // 3. Purchase landed cost and Sales profit update dynamically!
  assert.equal(pSheet.getLastRow(), 2);
  assert.equal(pSheet.data[1][pHeaders.indexOf('Insurance')], 30);
  assert.equal(pSheet.data[1][pHeaders.indexOf('Cartage')], 70);
  // Net buy ream = (220 + 100) / 5 = 64
  assert.equal(pSheet.data[1][pHeaders.indexOf('Net Buy Ream')], 64);
  // Sales cost price updates to 64, profit updates to 176 - (2 * 64) = 176 - 128 = 48
  assert.equal(sSheet.data[1][sHeaders.indexOf('Cost Price')], 64);
  assert.equal(sSheet.data[1][sHeaders.indexOf('Profit')], 48);
});

test('handles unformatted or empty ProductWeights gracefully without throwing header errors', () => {
  const { context, source, wms } = createHarness();
  // Clear ProductWeights to simulate unformatted or newly created blank sheet
  const pw = wms.getSheetByName('ProductWeights');
  pw.data = [['Some Title Banner', ''], ['', '']];

  appendSource(source.getSheetByName('Orders (Readable)'), sourcePurchase('PO-PW-TEST', 2, 100, 0, 0));
  assert.doesNotThrow(() => {
    context.syncByTruckData();
  });

  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  assert.equal(pSheet.getLastRow(), 2);
});

test('populates all columns including Mill, Warehouse, Unit Type, Bill Type, and Recovered', () => {
  const { context, source, wms } = createHarness();
  const purchaseSource = source.getSheetByName('Orders (Readable)');
  const salesSource = source.getSheetByName('Workflow');

  appendSource(purchaseSource, sourcePurchase('PO-FULL-1', 10, 110, 50, 20, 'yes', '20/11/2026'));
  appendSource(salesSource, sourceSale('PO-FULL-1', 'BILL-100', 5, 20, '21/11/2026'));

  context.syncByTruckData();

  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  const sSheet = wms.getSheetByName('SalesLog_By Truck');
  const pHeaders = pSheet.data[0];
  const sHeaders = sSheet.data[0];

  // Verify Purchase row has no blank core fields
  assert.equal(pSheet.data[1][pHeaders.indexOf('Warehouse')], 'By Truck');
  assert.equal(pSheet.data[1][pHeaders.indexOf('Unit Type')], 'Ream');
  assert.equal(pSheet.data[1][pHeaders.indexOf('Bill Type')], 'GST');
  assert.ok(pSheet.data[1][pHeaders.indexOf('Mill')]);

  // Verify Sales row has no blank core fields
  assert.equal(sSheet.data[1][sHeaders.indexOf('Warehouse')], 'By Truck');
  assert.equal(sSheet.data[1][sHeaders.indexOf('Bill Type')], 'GST');
  assert.equal(sSheet.data[1][sHeaders.indexOf('Recovered?')], 'No');
  assert.ok(sSheet.data[1][sHeaders.indexOf('Mills')]);
});

test('preserves manually entered freight in PurchaseLog_By Truck when source has zero freight', () => {
  const { context, source, wms } = createHarness();
  const purchaseSource = source.getSheetByName('Orders (Readable)');
  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');

  // Initial purchase with 0 insurance and 0 freight from form/source
  appendSource(purchaseSource, sourcePurchase('PO-MANUAL-FREIGHT', 10, 110, 0, 0, 'yes', '20/11/2026'));
  context.syncByTruckData();

  const pHeaders = pSheet.data[0];
  const cartageCol = pHeaders.indexOf('Cartage');
  const netBuyCol = pHeaders.indexOf('Net Buy Ream');
  assert.equal(pSheet.data[1][cartageCol], 0);

  // User manually fills Freight (Cartage = 500) directly in the sheet
  pSheet.data[1][cartageCol] = 500;

  // Next sync cycle runs (source still has 0 freight)
  context.syncByTruckData();

  // Verify that the manually entered freight is PRESERVED and not wiped to 0!
  assert.equal(pSheet.data[1][cartageCol], 500);
  // Verify Net Buy Ream is recalculated to include the 500 freight
  const expectedNetBuy = (pSheet.data[1][pHeaders.indexOf('Amount')] + 500) / pSheet.data[1][pHeaders.indexOf('Qty')];
  assert.equal(pSheet.data[1][netBuyCol], expectedNetBuy);
});

test('normalizes BILT COPIER PLAIN to BILT WHITE COPIER and matches sales cost across aliases', () => {
  const { context, source, wms } = createHarness();
  const purchaseSource = source.getSheetByName('Orders (Readable)');
  const salesSource = source.getSheetByName('Workflow');
  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  const sSheet = wms.getSheetByName('SalesLog_By Truck');

  // Purchase entry entered as BILT COPIER PLAIN A4 75 GSM
  const pRow = sourcePurchase('PO-147', 10, 234, 0, 0, 'yes', '26/10/2026');
  pRow[3] = 'BILT COPIER PLAIN A4 75 GSM';
  appendSource(purchaseSource, pRow);

  // Sales entry entered as BILT WHITE COPIER A4 75 GSM
  const sRow = sourceSale('PO-147', 'BILL-147', 100, 15, '26/10/2026');
  sRow[56] = 'BILT WHITE COPIER A4 75 GSM';
  appendSource(salesSource, sRow);

  context.syncByTruckData();

  const pHeaders = pSheet.data[0];
  const sHeaders = sSheet.data[0];

  // Inward product should be normalized to BILT WHITE COPIER A4 75 GSM
  assert.equal(pSheet.data[1][pHeaders.indexOf('Product')], 'BILT WHITE COPIER A4 75 GSM');
  assert.equal(pSheet.data[1][pHeaders.indexOf('Mill')], 'BILT');

  // Sales product should be BILT WHITE COPIER A4 75 GSM
  assert.equal(sSheet.data[1][sHeaders.indexOf('Product')], 'BILT WHITE COPIER A4 75 GSM');
  assert.equal(sSheet.data[1][sHeaders.indexOf('Mills')], 'BILT');

  // Sales Cost should match the inward purchase net rate (10/kg), not fall back to rate (15/kg)
  const costPrice = sSheet.data[1][sHeaders.indexOf('Cost Price')];
  const saleRate = sSheet.data[1][sHeaders.indexOf('Rate')];
  const profit = sSheet.data[1][sHeaders.indexOf('Profit')];

  assert.ok(costPrice < saleRate, `Cost Price ${costPrice} should be lower than Sale Rate ${saleRate}`);
  assert.ok(profit > 0, `Profit ${profit} should be greater than 0`);
});

test('fixBiltCopierPlainLabels migrates existing rows in PurchaseLog_By Truck', () => {
  const { context, wms } = createHarness();
  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  const pHeaders = pSheet.data[0];

  // Pre-existing row with BILT COPIER PLAIN A4 75 GSM in PurchaseLog
  const row = paddedRow(pHeaders.length, {
    [pHeaders.indexOf('Product')]: 'BILT COPIER PLAIN A4 75 GSM',
    [pHeaders.indexOf('PO No')]: '147',
    [pHeaders.indexOf('Mill')]: 'BILT'
  });
  pSheet.data.push(row);

  const result = context.fixBiltCopierPlainLabels();
  assert.equal(result.fixedInward, 1);
  assert.equal(pSheet.data[1][pHeaders.indexOf('Product')], 'BILT WHITE COPIER A4 75 GSM');
});

test('dedupeByTruckSheet_ removes duplicate rows when sales or purchase repeat', () => {
  const { context, wms } = createHarness();
  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  const pHeaders = pSheet.data[0];

  // Add duplicate purchase rows for PO 147
  const row1 = paddedRow(pHeaders.length, {
    [pHeaders.indexOf('Product')]: 'BILT WHITE COPIER A4 75 GSM',
    [pHeaders.indexOf('PO No')]: '147',
    [pHeaders.indexOf('Qty')]: 100
  });
  const row2 = paddedRow(pHeaders.length, {
    [pHeaders.indexOf('Product')]: 'BILT WHITE COPIER A4 75 GSM',
    [pHeaders.indexOf('PO No')]: '147',
    [pHeaders.indexOf('Qty')]: 100
  });
  pSheet.data.push(row1, row2);
  assert.equal(pSheet.getLastRow(), 3);

  const deleted = context.dedupeByTruckSheet_(pSheet, 'purchase');
  assert.equal(deleted, 1);
  assert.equal(pSheet.getLastRow(), 2);
});

test('skips purchase and sales rows dated before October 1, 2026 (such as July 2026)', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');
  const workflow = source.getSheetByName('Workflow');

  // Purchase with July 2026 date (pre-October)
  appendSource(orders, sourcePurchase('PO-JULY', 2, 100, 0, 0, 'yes', '15/07/2026'));
  // Purchase with October 2026 date (valid)
  appendSource(orders, sourcePurchase('PO-OCT', 2, 100, 0, 0, 'yes', '05/10/2026'));

  // Sales with July 2026 date (pre-October, e.g. NR Copier 2000)
  appendSource(workflow, sourceSale('PO-JULY', 'B-JULY', 2000, 3, '20/07/2026'));
  // Sales with November 2026 date (valid)
  appendSource(workflow, sourceSale('PO-OCT', 'B-OCT', 10, 3, '15/11/2026'));

  context.syncByTruckData();

  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  const sSheet = wms.getSheetByName('SalesLog_By Truck');

  // Only the October purchase should be synced (1 row + header = 2)
  assert.equal(pSheet.getLastRow(), 2);
  const pHeaders = pSheet.data[0];
  assert.equal(pSheet.data[1][pHeaders.indexOf('PO No')], 'PO-OCT');

  // Only the November sale should be synced (1 row + header = 2)
  assert.equal(sSheet.getLastRow(), 2);
  const sHeaders = sSheet.data[0];
  assert.equal(sSheet.data[1][sHeaders.indexOf('PO No')], 'PO-OCT');
});

test('cleanPreOctoberByTruckData removes pre-October rows and cleans NR Copier negative stock', () => {
  const { context, wms } = createHarness();
  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  const sSheet = wms.getSheetByName('SalesLog_By Truck');
  const mSheet = wms.getSheetByName('MasterStock');
  const pHeaders = pSheet.data[0];
  const sHeaders = sSheet.data[0];

  // Insert a July automated sale row (e.g. NR Copier July sale that caused negative stock)
  sSheet.data.push(paddedRow(sHeaders.length, {
    [sHeaders.indexOf('Date')]: new Date(2026, 6, 20),
    [sHeaders.indexOf('Product')]: 'NR COPIER A4 75 GSM',
    [sHeaders.indexOf('Qty')]: 2000,
    [sHeaders.indexOf('Warehouse')]: 'By Truck',
    [sHeaders.indexOf('__WMS_SOURCE_KEY')]: 'sales:175'
  }));

  // Insert a valid October sale row
  sSheet.data.push(paddedRow(sHeaders.length, {
    [sHeaders.indexOf('Date')]: new Date(2026, 9, 15),
    [sHeaders.indexOf('Product')]: 'NR COPIER A4 75 GSM',
    [sHeaders.indexOf('Qty')]: 50,
    [sHeaders.indexOf('Warehouse')]: 'By Truck',
    [sHeaders.indexOf('__WMS_SOURCE_KEY')]: 'sales:350'
  }));

  // MasterStock currently has -2000 for NR Copier
  mSheet.data.push([
    'NR Agarwal', 'NR COPIER A4 75 GSM', 'By Truck', -2000, 300, 0, -600000, 'Ream'
  ]);

  const res = context.cleanPreOctoberByTruckData();
  assert.equal(res.status, 'success');
  assert.equal(res.sDeleted, 1); // July sale removed

  // Remaining rows in SalesLog: header + 1 valid October sale
  assert.equal(sSheet.getLastRow(), 2);
  assert.equal(sSheet.data[1][sHeaders.indexOf('Qty')], 50);

  // MasterStock negative stock reset to 0
  assert.equal(mSheet.data[1][3], 0);
});

test('handles Transfer Status: "no" goes to Khera Kalan (skipped by By Truck), "yes" goes to By Truck', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');
  const workflow = source.getSheetByName('Workflow');
  const weights = wms.getSheetByName('ProductWeights');
  weights.data.push(['BILT WHITE COPIER A4 70 GSM', 2.18]);
  weights.data.push(['BILT WHITE COPIER A4 75 GSM', 2.34]);

  // Two purchases on 04/11/2026:
  // 1. Row 287: PO-BILT-1, 70 GSM (1260 reams), Transfer Status = 'no' -> Goes to Khera Kalan warehouse! (Skipped by By Truck)
  // 2. Row 288: PO-BILT-2, 75 GSM (5260 reams), Transfer Status = 'yes' -> Goes to By Truck!
  appendSource(orders, paddedRow(30, {
    0: 'PO-BILT-1', 3: 'BILT WHITE COPIER A4 70 GSM', 6: 64, 7: 2746.8, 22: '04/11/2026 13:51', 25: 'no', 28: 0, 29: 0
  }));
  appendSource(orders, paddedRow(30, {
    0: 'PO-BILT-2', 3: 'BILT WHITE COPIER A4 75 GSM', 6: 64, 7: 12308.4, 22: '04/11/2026 13:51', 25: 'yes', 28: 0, 29: 0
  }));

  // Add a sale
  appendSource(workflow, sourceSale('PO-BILT-2', 'B-101', 100, 3, '05/11/2026'));

  context.syncByTruckData();

  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  const sSheet = wms.getSheetByName('SalesLog_By Truck');

  // Only the 'yes' transfer status inward (5260 reams) should be in By Truck! (1 record + 1 header = 2 rows)
  assert.equal(pSheet.getLastRow(), 2);
  const pHeaders = pSheet.data[0];
  assert.equal(pSheet.data[1][pHeaders.indexOf('Qty')], 5260);
  assert.equal(pSheet.data[1][pHeaders.indexOf('PO No')], 'PO-BILT-2');

  // Add duplicate sale manually to simulate shifted row duplicate
  const sHeaders = sSheet.data[0];
  sSheet.data.push(paddedRow(sHeaders.length, {
    [sHeaders.indexOf('Bill No')]: 'B-101',
    [sHeaders.indexOf('Product')]: 'A4',
    [sHeaders.indexOf('Qty')]: 100,
    [sHeaders.indexOf('Warehouse')]: 'By Truck'
  }));
  assert.equal(sSheet.getLastRow(), 3);

  // cleanByTruckDuplicates should delete the duplicate
  const res = context.cleanByTruckDuplicates();
  assert.equal(res.status, 'success');
  assert.equal(res.sDeleted, 1);
  assert.equal(sSheet.getLastRow(), 2);
});

test('syncSatijaPaperTrucksToKheraPurchase_ syncs truck with Party=Satija Paper to PurchaseLog_Khera Kalan', () => {
  const { context, source, wms } = createHarness();
  const workflow = source.getSheetByName('Workflow');
  const weights = wms.getSheetByName('ProductWeights');
  weights.data.push(['BILT WHITE COPIER A4 75 GSM', 2.34]);

  // Add PurchaseLog_Khera Kalan sheet to WMS
  const kheraPurchaseHeaders = [
    'Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount', 'Bill Type', 'Qty (KG)'
  ];
  wms.sheets['PurchaseLog_Khera Kalan'] = new FakeSheet('PurchaseLog_Khera Kalan', [kheraPurchaseHeaders]);

  // Add a sale in Workflow where Party is "SATIJA PAPER"
  appendSource(workflow, paddedRow(70, {
    1: 'PO-TRUCK-1',
    18: 'SATIJA PAPER',
    23: 'Mr. Mukesh',
    34: 'BILL-SP-01',
    39: '10/11/2026',
    56: 'BILT WHITE COPIER A4 75 GSM',
    57: 500,
    60: 65
  }));

  context.syncByTruckData();

  const kSheet = wms.getSheetByName('PurchaseLog_Khera Kalan');
  assert.equal(kSheet.getLastRow(), 2);
  const kHeaders = kSheet.data[0];
  const row = kSheet.data[1];
  assert.equal(row[kHeaders.indexOf('Warehouse')], 'Khera Kalan');
  assert.equal(row[kHeaders.indexOf('Qty')], 500);
  assert.equal(row[kHeaders.indexOf('Product')], 'BILT WHITE COPIER A4 75 GSM');
});

test('syncKheraPurchasesFromOrders_ syncs Orders row with Transfer Status=no to PurchaseLog_Khera Kalan (e.g. 1260 reams)', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');
  const weights = wms.getSheetByName('ProductWeights');
  weights.data.push(['BILT WHITE COPIER A4 70 GSM', 2.18]);
  weights.data.push(['BILT WHITE COPIER A4 75 GSM', 2.34]);

  const kheraPurchaseHeaders = [
    'Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount', 'Bill Type', 'Qty (KG)'
  ];
  wms.sheets['PurchaseLog_Khera Kalan'] = new FakeSheet('PurchaseLog_Khera Kalan', [kheraPurchaseHeaders]);

  // Order with Transfer Status = 'no' (e.g. Row 287 in Orders: PO 153, 2746.8 Kg = 1260 Reams)
  appendSource(orders, paddedRow(30, {
    0: 'PO-SP/26-27/0153',
    3: 'BILT WHITE COPIER A4 70 GSM',
    6: 63,
    7: 2746.8,
    22: '01/11/2026 13:51',
    25: 'no',
    28: 0,
    29: 0
  }));

  context.syncByTruckData();

  const kSheet = wms.getSheetByName('PurchaseLog_Khera Kalan');
  assert.equal(kSheet.getLastRow(), 2);
  const kHeaders = kSheet.data[0];
  const row = kSheet.data[1];
  assert.equal(row[kHeaders.indexOf('Warehouse')], 'Khera Kalan');
  assert.equal(row[kHeaders.indexOf('Product')], 'BILT WHITE COPIER A4 70 GSM');
  assert.equal(row[kHeaders.indexOf('Qty')], 1260); // 2746.8 / 2.18 = 1260
  assert.equal(row[kHeaders.indexOf('Price')], 137.34); // 63 * 2.18
  assert.equal(row[kHeaders.indexOf('Amount')], 173048.4);
});

test('syncs recent Dec+ By Truck dispatches on older PO rows (< 273) without importing Oct/Nov rows < 273', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');

  // Old October row above 273 -> must NOT re-import
  orders.data[150] = sourcePurchase('PO-OLD-OCT', 2, 100, 0, 0, 'yes', '15/10/2026');
  // Older PO above 273 dispatched in Dec 2026 -> MUST sync!
  orders.data[200] = sourcePurchase('PO-OLD-PO-DEC-DISPATCH', 2, 100, 'Nil', 'Nil', 'yes', '2026-12-03');

  context.syncByTruckData();

  const pSheet = wms.getSheetByName('PurchaseLog_By Truck');
  assert.equal(pSheet.getLastRow(), 2);
  assert.equal(pSheet.data[1][pSheet.data[0].indexOf('PO No')], 'PO-OLD-PO-DEC-DISPATCH');
});

test('dynamically updates 0 Cost Price Non-GST sales history when Non-GST price arrives in Master/Purchase', () => {
  const wms = new FakeSpreadsheet({
    'PurchaseLog_Khera Kalan': new FakeSheet('PurchaseLog_Khera Kalan', [
      ['Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount', 'Bill Type']
    ]),
    'SalesLog_Khera Kalan': new FakeSheet('SalesLog_Khera Kalan', [
      ['Date', 'Sales Person', 'Pad No.', 'Bill No.', 'Party Name', 'Mills', 'Product', 'Warehouse', 'Bill Type', 'Qty', 'Rate', 'Discount', 'Amount', 'Freight', 'Recovered?', 'Cost Price', 'Profit'],
      [new Date('2026-12-01'), 'Mr. Mukesh', '1', '00', 'TEST PARTY', 'Satia', 'SATIA A4 70 GSM', 'Khera Kalan', 'NON-GST', 10, 220, 0, 2200, 0, 'No', 0, 2200]
    ]),
    MasterStock: new FakeSheet('MasterStock', [
      ['Mill', 'Product', 'Warehouse', 'Total Qty', 'Avg_GST', 'Avg_NonGST', 'Total Value', 'Unit'],
      ['Satia', 'SATIA A4 70 GSM', 'Khera Kalan', 50, 210, 0, 10500, 'Ream']
    ])
  });

  const propStore = {};
  const context = {
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => propStore[k] || null,
        setProperty: (k, v) => { propStore[k] = String(v); },
        deleteProperty: k => { delete propStore[k]; }
      })
    },
    LockService: {
      getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} })
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => wms,
      flush() {},
      getUi: () => ({ ButtonSet: { OK: 'OK' }, alert() {} })
    },
    Utilities: {
      formatDate: d => new Date(d).toISOString().slice(0, 10)
    },
    Number, Math, String, Date, Array, Set, Map, Object, JSON, Error,
    Logger: { log() {} }
  };

  const codeScript = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
  vm.runInNewContext(codeScript, context);

  // User saves a Non-GST rate via STOCK_IN (qty=0, billType='NON-GST', price=190)
  const res = context.processData({
    action: 'STOCK_IN',
    date: '2026-12-04',
    warehouse: 'Khera Kalan',
    billType: 'NON-GST',
    items: [{ mill: 'Satia', product: 'SATIA A4 70 GSM', qty: 0, price: 190, billType: 'NON-GST', unit: 'Ream' }]
  });
  assert.equal(res.status, 'success');

  // MasterStock Avg_NonGST updated to 190
  const mSheet = wms.getSheetByName('MasterStock');
  assert.equal(mSheet.data[1][5], 190);

  // SalesLog_Khera Kalan row with Cost Price 0 MUST dynamically update to 190 and Profit = 2200 - 1900 = 300!
  const sSheet = wms.getSheetByName('SalesLog_Khera Kalan');
  assert.equal(sSheet.data[1][15], 190);
  assert.equal(sSheet.data[1][16], 300);
});

test('updates 0 Cost Price Non-GST sales history when MasterStock Avg_NonGST is edited directly or detected by checkAndSyncNewRows', () => {
  const wms = new FakeSpreadsheet({
    'PurchaseLog_Khera Kalan': new FakeSheet('PurchaseLog_Khera Kalan', [
      ['Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount', 'Bill Type']
    ]),
    'SalesLog_Khera Kalan': new FakeSheet('SalesLog_Khera Kalan', [
      ['Date', 'Sales Person', 'Pad No.', 'Bill No.', 'Party Name', 'Mills', 'Product', 'Warehouse', 'Bill Type', 'Qty', 'Rate', 'Discount', 'Amount', 'Freight', 'Recovered?', 'Cost Price', 'Profit'],
      [new Date('2026-12-01'), 'Mr. Mukesh', '1', '00', 'TEST PARTY', '', 'SATIA A4 70 GSM', 'Khera Kalan', 'NON-GST', 10, 220, 0, 2200, 0, 'No', 0, 2200]
    ]),
    MasterStock: new FakeSheet('MasterStock', [
      ['Mill', 'Product', 'Warehouse', 'Total Qty', 'Avg_GST', 'Avg_NonGST', 'Total Value', 'Unit'],
      ['Satia', 'SATIA A4 70 GSM', 'Khera Kalan', 50, 210, 0, 10500, 'Ream']
    ])
  });

  const propStore = {};
  const context = {
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => propStore[k] || null,
        setProperty: (k, v) => { propStore[k] = String(v); },
        deleteProperty: k => { delete propStore[k]; }
      })
    },
    LockService: {
      getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} })
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => wms,
      flush() {},
      getUi: () => ({ ButtonSet: { OK: 'OK' }, alert() {} })
    },
    Utilities: {
      formatDate: d => new Date(d).toISOString().slice(0, 10)
    },
    Number, Math, String, Date, Array, Set, Map, Object, JSON, Error,
    Logger: { log() {} }
  };

  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), context);

  // User edits MasterStock Avg_NonGST directly to 195 (even when SalesLog row had blank Mills!)
  const mSheet = wms.getSheetByName('MasterStock');
  mSheet.data[1][5] = 195;

  // Simulate background checkAndSyncNewRows detecting MasterStock rate change
  context.checkAndSyncNewRows(false);

  const sSheet = wms.getSheetByName('SalesLog_Khera Kalan');
  assert.equal(sSheet.data[1][15], 195);
  assert.equal(sSheet.data[1][16], 250);
});

test('automatically sets Non-GST cost = GST buy price + 9%, keeps last price at 0 stock, updates on new price, and updates Sales History', () => {
  const wms = new FakeSpreadsheet({
    'PurchaseLog_Khera Kalan': new FakeSheet('PurchaseLog_Khera Kalan', [
      ['Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount', 'Bill Type']
    ]),
    'SalesLog_Khera Kalan': new FakeSheet('SalesLog_Khera Kalan', [
      ['Date', 'Sales Person', 'Pad No.', 'Bill No.', 'Party Name', 'Mills', 'Product', 'Warehouse', 'Bill Type', 'Qty', 'Rate', 'Discount', 'Amount', 'Freight', 'Recovered?', 'Cost Price', 'Profit'],
      [new Date('2026-12-01'), 'Mr. Mukesh', '1', '00', 'PARTY A', 'BILT', 'BILT WHITE COPIER A4 75 GSM', 'Khera Kalan', 'NON-GST', 10, 250, 0, 2500, 0, 'No', 0, 2500]
    ]),
    MasterStock: new FakeSheet('MasterStock', [
      ['Mill', 'Product', 'Warehouse', 'Total Qty', 'Avg_GST', 'Avg_NonGST', 'Total Value', 'Unit']
    ])
  });

  const propStore = {};
  const context = {
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => propStore[k] || null,
        setProperty: (k, v) => { propStore[k] = String(v); },
        deleteProperty: k => { delete propStore[k]; }
      })
    },
    LockService: {
      getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} })
    },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => wms,
      flush() {},
      toast() {},
      getUi: () => ({ ButtonSet: { OK: 'OK' }, alert() {} })
    },
    Utilities: {
      formatDate: d => new Date(d).toISOString().slice(0, 10)
    },
    Number, Math, String, Date, Array, Set, Map, Object, JSON, Error,
    Logger: { log() {} }
  };

  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), context);

  // 1. GST Purchase of 20 reams @ 200 -> Avg_GST = 200, Avg_NonGST = 200 * 1.09 = 218
  const resIn1 = context.processData({
    action: 'STOCK_IN',
    date: '2026-12-02',
    warehouse: 'Khera Kalan',
    billType: 'GST',
    items: [{ mill: 'BILT', product: 'BILT WHITE COPIER A4 75 GSM', qty: 20, price: 200, billType: 'GST', unit: 'Ream' }]
  });
  assert.equal(resIn1.status, 'success');

  const mSheet = wms.getSheetByName('MasterStock');
  const sSheet = wms.getSheetByName('SalesLog_Khera Kalan');
  assert.equal(mSheet.data[1][3], 10);  // 20 inward - 10 prior sale
  assert.equal(mSheet.data[1][4], 200); // Avg_GST
  assert.equal(mSheet.data[1][5], 218); // Avg_NonGST = 200 + 9% = 218
  // Existing 0 Cost Price Non-GST sales row automatically updated to 218, Profit = 2500 - 2180 = 320!
  assert.equal(sSheet.data[1][15], 218);
  assert.equal(sSheet.data[1][16], 320);

  // 2. Sell remaining 10 reams (Total Qty drops to 0) -> Last GST (200) and Non-GST (218) MUST stay frozen!
  const resOut = context.processData({
    action: 'STOCK_OUT',
    date: '2026-12-03',
    warehouse: 'Khera Kalan',
    padNo: '2',
    billNo: '00',
    partyName: 'PARTY B',
    salesPerson: 'Mr. Mukesh',
    items: [{ mill: 'BILT', product: 'BILT WHITE COPIER A4 75 GSM', qty: 10, price: 260, billType: 'NON-GST' }]
  });
  assert.equal(resOut.status, 'success');
  assert.equal(mSheet.data[1][3], 0);
  assert.equal(mSheet.data[1][4], 200); // Kept frozen at 200
  assert.equal(mSheet.data[1][5], 218); // Kept frozen at 218
  assert.equal(sSheet.data[2][15], 218); // New Non-GST sale got 218

  // 3. New GST purchase arrives @ 300 -> Master updates to 300 GST & 327 Non-GST (300 + 9%)
  context.processData({
    action: 'STOCK_IN',
    date: '2026-12-04',
    warehouse: 'Khera Kalan',
    billType: 'GST',
    items: [{ mill: 'BILT', product: 'BILT WHITE COPIER A4 75 GSM', qty: 10, price: 300, billType: 'GST', unit: 'Ream' }]
  });
  assert.equal(mSheet.data[1][4], 300);
  assert.equal(mSheet.data[1][5], 327);

  // 4. applyNinePercentNonGstSystem() updates ALL Non-GST sales history with calculated +9% cost price
  sSheet.data[1][15] = 0; // simulate uncosted history row
  const resApply = context.applyNinePercentNonGstSystem();
  assert.equal(resApply.status, 'success');
  assert.equal(sSheet.data[1][15], 327);
  assert.equal(sSheet.data[2][15], 327);
});

test('syncKheraPurchasesFromOrders_ is idempotent for 01/11/2026 BILT rows and cleanRepeatedKheraBiltDuplicates removes US-flipped duplicates', () => {
  const { context, source, wms } = createHarness();
  const orders = source.getSheetByName('Orders (Readable)');
  const weights = wms.getSheetByName('ProductWeights');
  weights.data.push(['BILT WHITE COPIER A4 70 GSM', 2.18]);
  weights.data.push(['BILT WHITE COPIER A4 75 GSM', 2.34]);

  const kheraPurchaseHeaders = [
    'Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount', 'Bill Type', 'Qty (KG)'
  ];
  wms.sheets['PurchaseLog_Khera Kalan'] = new FakeSheet('PurchaseLog_Khera Kalan', [kheraPurchaseHeaders]);

  // Simulate Orders (Readable) rows with 01/11/2026 (Transfer Status = no) + 1 pending blank Transfer Status row
  appendSource(orders, paddedRow(30, {
    0: 'PO-BILT-70', 3: 'BILT WHITE COPIER A4 70 GSM', 6: 63, 7: 2746.8, 22: '01/11/2026 13:51', 25: 'no'
  }));
  appendSource(orders, paddedRow(30, {
    0: 'PO-PENDING', 3: 'BILT WHITE COPIER A4 75 GSM', 6: 63, 7: 12308.4, 22: '01/11/2026 13:51', 25: ''
  }));

  context.syncByTruckData();
  context.syncByTruckData();
  context.syncByTruckData();

  const kSheet = wms.getSheetByName('PurchaseLog_Khera Kalan');
  // Must only have 1 row (no duplicates, and blank Transfer Status skipped!) and Date must be Nov 1 2026 Date object
  assert.equal(kSheet.getLastRow(), 2);
  assert.equal(Object.prototype.toString.call(kSheet.data[1][0]), '[object Date]');
  assert.equal(kSheet.data[1][0].getMonth(), 10); // November
  assert.equal(kSheet.data[1][0].getDate(), 1);

  // Now simulate existing US-locale-flipped 11/01/2026 duplicates already present in sheet
  kSheet.data = [
    kheraPurchaseHeaders,
    [new Date(2026, 0, 11), 'BILT', 'BILT WHITE COPIER A4 70 GSM', 'Khera Kalan', 'Ream', 1260, 137.34, 173048.4, 'GST', 2746.8],
    [new Date(2026, 0, 11), 'BILT', 'BILT WHITE COPIER A4 70 GSM', 'Khera Kalan', 'Ream', 1260, 137.34, 173048.4, 'GST', 2746.8],
    [new Date(2026, 0, 11), 'BILT', 'BILT WHITE COPIER A4 70 GSM', 'Khera Kalan', 'Ream', 1260, 137.34, 173048.4, 'GST', 2746.8]
  ];
  // Running syncByTruckData must NOT add a 4th duplicate even when sheet has Jan 11 flipped date!
  context.syncByTruckData();
  assert.equal(kSheet.getLastRow(), 4);

  // Running cleanRepeatedKheraBiltDuplicates in Code.gs cleans down to 1 row & fixes date back to Nov 1 2026!
  const propStore = {};
  const codeContext = {
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => propStore[k] || null,
        setProperty: (k, v) => { propStore[k] = String(v); },
        deleteProperty: k => { delete propStore[k]; }
      })
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    SpreadsheetApp: { getActiveSpreadsheet: () => wms, flush() {}, toast() {}, getUi: () => ({ ButtonSet: { OK: 'OK' }, alert() {} }) },
    Utilities: { formatDate: d => new Date(d).toISOString().slice(0, 10) },
    Number, Math, String, Date, Array, Set, Map, Object, JSON, Error, Logger: { log() {} }
  };
  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), codeContext);

  const cleanRes = codeContext.cleanRepeatedKheraBiltDuplicates();
  assert.equal(cleanRes.status, 'success');
  assert.equal(cleanRes.deletedCount, 2);
  assert.equal(kSheet.getLastRow(), 2);
  assert.equal(kSheet.data[1][0].getMonth(), 10);
  assert.equal(kSheet.data[1][0].getDate(), 1);
});

test('resolves variant product names ((B)/(S)/WHITE), blank Mills, and cross-warehouse MasterStock fallback for Non-GST 0 Cost Prices', () => {
  const wms = new FakeSpreadsheet({
    'PurchaseLog_Khera Kalan': new FakeSheet('PurchaseLog_Khera Kalan', [
      ['Date', 'Mill', 'Product', 'Warehouse', 'Unit Type', 'Qty', 'Price', 'Amount', 'Bill Type']
    ]),
    'SalesLog_Khera Kalan': new FakeSheet('SalesLog_Khera Kalan', [
      ['Date', 'Sales Person', 'Pad No.', 'Bill No.', 'Party Name', 'Mills', 'Product', 'Warehouse', 'Bill Type', 'Qty', 'Rate', 'Discount', 'Amount', 'Freight', 'Recovered?', 'Cost Price', 'Profit'],
      [new Date('2026-11-25'), 'Mr. Mukesh Shukla', '', '', 'Bansal Stationers', '', 'REFLECTION A4 70 GSM', 'Khera Kalan', 'NON-GST', 100, 196, 0, 19600, 0, 'No', 0, 19600],
      [new Date('2026-11-27'), 'Mr. Pawan Negi', '', '', 'Om Sai Photo Copier', '', 'REFLECTION A3 70 GSM', 'Khera Kalan', 'NON-GST', 25, 421, 0, 10525, 0, 'No', 0, 10525],
      [new Date('2026-12-02'), 'Mr. Mukesh Shukla', '', '', 'Bansal Stationers', 'Andhra', 'REFLECTION A4 70 GSM (B)', 'Khera Kalan', 'NON-GST', 1100, 200.8, 0, 220880, 0, 'No', 0, 220880]
    ]),
    ProductMaster: new FakeSheet('ProductMaster', [
      ['S.No', 'Category', 'Product Name'],
      [1, 'Andhra', 'REFLECTION WHITE A4 70 GSM (S)'],
      [2, 'Andhra', 'REFLECTION A3 70 GSM (B)']
    ]),
    MasterStock: new FakeSheet('MasterStock', [
      ['Mill', 'Product', 'Warehouse', 'Total Qty', 'Avg_GST', 'Avg_NonGST', 'Total Value', 'Unit'],
      ['Andhra', 'REFLECTION WHITE A4 70 GSM (S)', 'Khera Kalan', 500, 166.19, 0, 83095, 'Ream'],
      ['Andhra', 'REFLECTION A3 70 GSM (B)', 'Mukherjee Nagar', 50, 350, 0, 17500, 'Ream']
    ])
  });

  const propStore = {};
  const context = {
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => propStore[k] || null,
        setProperty: (k, v) => { propStore[k] = String(v); },
        deleteProperty: k => { delete propStore[k]; }
      })
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    SpreadsheetApp: { getActiveSpreadsheet: () => wms, flush() {}, toast() {}, getUi: () => ({ ButtonSet: { OK: 'OK' }, alert() {} }) },
    Utilities: { formatDate: d => new Date(d).toISOString().slice(0, 10) },
    Number, Math, String, Date, Array, Set, Map, Object, JSON, Error, Logger: { log() {} }
  };

  vm.runInNewContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), context);
  context.recalcSalesLogProfit(wms, null, null, 'Khera Kalan');

  const sSheet = wms.getSheetByName('SalesLog_Khera Kalan');
  // Row 1 (REFLECTION A4 70 GSM -> matches REFLECTION WHITE A4 70 GSM (S) @ 166.19 * 1.09 = 181.15, Mill = Andhra)
  assert.equal(sSheet.data[1][5], 'Andhra');
  assert.equal(sSheet.data[1][15], 181.15);
  assert.equal(sSheet.data[1][16], Number((19600 - 100 * 181.15).toFixed(2)));

  // Row 2 (REFLECTION A3 70 GSM -> cross-WH fallback REFLECTION A3 70 GSM (B) @ 350 * 1.09 = 381.5, Mill = Andhra)
  assert.equal(sSheet.data[2][5], 'Andhra');
  assert.equal(sSheet.data[2][15], 381.5);
  assert.equal(sSheet.data[2][16], Number((10525 - 25 * 381.5).toFixed(2)));

  // Row 3 (REFLECTION A4 70 GSM (B) -> variant matches REFLECTION WHITE A4 70 GSM (S) @ 181.15)
  assert.equal(sSheet.data[3][15], 181.15);
  assert.equal(sSheet.data[3][16], Number((220880 - 1100 * 181.15).toFixed(2)));
});

