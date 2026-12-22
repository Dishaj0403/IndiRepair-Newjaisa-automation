
const NJ_COST_ID = '1pZQBxsz2g6Xg3I9_ueivT7udhHk_m0ZqgWndVnSrzyQ';

const NJ_COST_HEADERS = [
  'Client',
  'Case ID',
  'Order Date',
  'Spare Part',
  'Total Cost Price',
  'Total Selling Price'
];

const NJ_MARKUP = {
  Battery: 300,
  Fan: 300,
  Keyboard: 300,
  Touchpad: 300,
  Camera: 300,
  RAM: 400,
  SSD: 400,
  Display: 500,
  'Body Replacement': 500,
  Miscellaneous: 150
};


// ==========================================
// SHEET CONFIGURATION
// ==========================================

function njCostSheets_() {

  const { source, vendor } = njTestSheets_();

  const book = SpreadsheetApp.openById(NJ_COST_ID);

  const ledger =
    book.getSheetByName('Internal_Orders') ||
    book.insertSheet('Internal_Orders');

  if (!ledger.getLastRow()) {

    ledger.getRange(1, 1, 1, 6)
      .setValues([NJ_COST_HEADERS]);

    njFormatCostSheet_(ledger);
  }

  const headers = ledger
    .getRange(1, 1, 1, 6)
    .getDisplayValues()[0];

  if (headers.join('|') !== NJ_COST_HEADERS.join('|')) {
    throw Error(
      'Internal ledger headers mismatch. Run migrateInternalCostSheet first.'
    );
  }

  const vh = [
    'Spare Part',
    'Model Number',
    'Quantity',
    'Cost Price',
    'Warranty',
    'Remarks',
    'Order Action',
    'Status',
    'Order Date',
    'Quotation Notified At',
    'Order Notified At',
    'Request ID'
  ];

  if (
    vendor.getRange(1, 1, 1, 12)
      .getDisplayValues()[0].join('|') !== vh.join('|')
  ) {
    throw Error('Vendor headers mismatch');
  }

  const h = source.getRange(1, 26, 1, 4)
    .getDisplayValues()[0]
    .map(x => x.trim().toLowerCase());

  if (
    h.join('|') !==
    'cost|spare part details|approval sent|approval received'
  ) {
    throw Error('Master pricing headers mismatch');
  }

  return { source, vendor, ledger };
}


// ==========================================
// FORMAT INTERNAL COST SHEET
// ==========================================

function njFormatCostSheet_(ledger) {

  ledger.getRange(1, 1, 1, 6)
    .setFontWeight('bold')
    .setBackground('#1f2937')
    .setFontColor('#ffffff');

  ledger.setFrozenRows(1);

  ledger.getRange('A2:B').setNumberFormat('@');

  ledger.getRange('C2:C')
    .setNumberFormat('dd/MM/yyyy');

  ledger.getRange('E2:F')
    .setNumberFormat('₹#,##0.00');

  ledger.autoResizeColumns(1, 6);
}


// ==========================================
// MIGRATE EXISTING INTERNAL COST SHEET
// ==========================================

function migrateInternalCostSheet() {

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {

    const book = SpreadsheetApp.openById(NJ_COST_ID);

    const ledger =
      book.getSheetByName('Internal_Orders') ||
      book.insertSheet('Internal_Orders');

    if (!ledger.getLastRow()) {

      ledger.getRange(1, 1, 1, 6)
        .setValues([NJ_COST_HEADERS]);

      njFormatCostSheet_(ledger);
      return;
    }

    const data = ledger.getDataRange().getValues();

    if (
      data[0].slice(0, 6).join('|') ===
      NJ_COST_HEADERS.join('|')
    ) {
      Logger.log('Sheet already migrated');
      return;
    }

    const oldFiveHeaders = [
      'Case ID',
      'Order Date',
      'Spare Part',
      'Total Cost Price',
      'Total Selling Price'
    ];

    const oldFifteenHeaders = [
      'Order ID', 'Case ID', 'Order Date',
      'Model Number', 'Spare Part', 'Quantity',
      'Cost Price per Unit', 'Markup per Unit',
      'Selling Price per Unit', 'Total Cost Price',
      'Total Selling Price', 'Total Markup',
      'Warranty', 'Remarks', 'Master Updated'
    ];

    const isFive =
      data[0].slice(0, 5).join('|') ===
      oldFiveHeaders.join('|');

    const isFifteen =
      data[0].slice(0, 15).join('|') ===
      oldFifteenHeaders.join('|');

    if (!isFive && !isFifteen) {
      throw Error('Unrecognized ledger format');
    }

    // Stop the existing sync trigger during migration.
    ScriptApp.getProjectTriggers()
      .filter(t => t.getHandlerFunction() === 'syncInternalOrders')
      .forEach(t => ScriptApp.deleteTrigger(t));

    // Backup existing data.
    ledger.copyTo(book)
      .setName('Cost_Backup_' + Date.now());

    const props = PropertiesService.getScriptProperties();

    if (isFive) {

      // Insert Client without changing existing row numbers.
      ledger.insertColumnBefore(1);

      ledger.getRange(1, 1, 1, 6)
        .setValues([NJ_COST_HEADERS]);

      if (data.length > 1) {

        const clients = data.slice(1).map(d => [
          d.every(v => v === '') ? '' : (d[0] ? 'NJ' : 'B2C')
        ]);

        ledger.getRange(2, 1, clients.length, 1)
          .setValues(clients);
      }

    } else {

      const output = [NJ_COST_HEADERS];

      for (const d of data.slice(1)) {

        if (!d[0]) continue;

        const client = d[1] ? 'NJ' : 'B2C';

        output.push([
          client,
          String(d[1] || ''),
          d[2],
          d[4],
          d[9],
          d[10]
        ]);

        props.setProperty(
          'NJ_COST_ORDER_' + d[0],
          JSON.stringify({
            client: client,
            caseId: String(d[1] || ''),
            row: output.length,
            part: d[4],
            quantity: d[5],
            cost: d[6],
            totalCost: d[9],
            totalSelling: d[10],
            warranty: String(d[12]),
            completed: Boolean(d[14])
          })
        );
      }

      ledger.clearContents();
      ledger.clearFormats();

      ledger.getRange('A:B').setNumberFormat('@');

      ledger.getRange(1, 1, output.length, 6)
        .setValues(output);
    }

    if (ledger.getMaxColumns() > 6) {
      ledger.deleteColumns(
        7,
        ledger.getMaxColumns() - 6
      );
    }

    njFormatCostSheet_(ledger);

    SpreadsheetApp.flush();

    Logger.log('Internal cost sheet migrated successfully');

  } finally {
    lock.releaseLock();
  }
}


// ==========================================
// SETUP AUTOMATIC TRIGGER
// ==========================================

function setupInternalPricing() {

  njCostSheets_();

  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncInternalOrders')
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('syncInternalOrders')
    .timeBased()
    .everyMinutes(1)
    .create();

  Logger.log('Internal pricing trigger created');
}


// ==========================================
// FIND NEWJAISA CASE
// ==========================================

function njFindCase_(s, id) {

  const rows = s.getRange(
    2,
    3,
    Math.max(1, s.getLastRow() - 1),
    1
  ).getDisplayValues();

  const hits = rows
    .map((r, i) =>
      r[0].trim() === String(id).trim() ? i + 2 : 0
    )
    .filter(Boolean);

  if (hits.length !== 1) {
    throw Error('Case missing or duplicated: ' + id);
  }

  return hits[0];
}


// ==========================================
// SAFE TEXT
// ==========================================

function njCostSafeText_(value) {

  const text = String(value == null ? '' : value);

  return /^[=+\-@]/.test(text)
    ? "'" + text
    : text;
}


// ==========================================
// ROUND PRICE
// ==========================================

function njCostRound_(value) {
  return Math.round(value * 100) / 100;
}


// ==========================================
// ORDER VALIDATION
// ==========================================

function njBuildCostOrder_(d, client, caseId) {

  const part = String(d[0]).trim();
  const quantity = Number(d[2]);
  const cost = Number(d[3]);
  const warranty = String(d[4]).trim();

  if (!Object.prototype.hasOwnProperty.call(NJ_MARKUP, part)) {
    throw Error('Unknown spare part: ' + part);
  }

  if (!Number.isSafeInteger(quantity) || quantity < 1) {
    throw Error('Invalid quantity');
  }

  if (!Number.isFinite(cost) || cost <= 0) {
    throw Error('Invalid cost price');
  }

  if (!warranty) {
    throw Error('Warranty missing');
  }

  if (!(d[8] instanceof Date) || isNaN(d[8].getTime())) {
    throw Error('Invalid order date');
  }

  const selling = njCostRound_(cost + NJ_MARKUP[part]);

  return {
    client: client,
    caseId: caseId,
    part: part,
    quantity: quantity,
    cost: cost,
    warranty: warranty,
    orderDate: d[8],
    totalCost: njCostRound_(cost * quantity),
    totalSelling: njCostRound_(selling * quantity),
    detail:
      part + ' — ' +
      quantity + ' unit(s) — ₹' +
      selling + ' per unit — ' +
      warranty + ' warranty'
  };
}


// ==========================================
// IDENTIFY MANUAL B2C ORDER
// ==========================================

function njB2COrderKey_(vendor, row, d) {

  // Store an internal identifier in the cell note.
  // The Request ID cell itself remains empty.

  const cell = vendor.getRange(row, 12);
  const note = cell.getNote();

  const match = note.match(
    /(?:^|\n)NJ_B2C_ID:([a-zA-Z0-9-]+)/
  );

  if (match) {
    return 'B2C_' + match[1];
  }

  const id = Utilities.getUuid();

  cell.setNote(
    (note ? note + '\n' : '') +
    'NJ_B2C_ID:' + id
  );

  SpreadsheetApp.flush();

  return 'B2C_' + id;
}


// ==========================================
// SAVE ORDER TO INTERNAL COST SHEET
// ==========================================

function njSaveCostOrder_(ledger, props, key, order) {

  let record = JSON.parse(
    props.getProperty(key) || 'null'
  );

  if (record) {

    if (
      record.caseId !== order.caseId ||
      record.part !== order.part ||
      record.quantity !== order.quantity ||
      record.cost !== order.cost ||
      record.totalSelling !== order.totalSelling ||
      record.warranty !== order.warranty
    ) {
      throw Error('Existing order details changed: ' + key);
    }

    if (record.completed) return record;

  } else {

    // Find a free row, including any reserved pending rows.
    let nextRow = ledger.getLastRow() + 1;

    const all = props.getProperties();

    for (const k of Object.keys(all)) {

      if (!k.startsWith('NJ_COST_ORDER_')) continue;

      const existing = JSON.parse(all[k]);

      if (Number(existing.row) >= nextRow) {
        nextRow = Number(existing.row) + 1;
      }
    }

    record = {
      client: order.client,
      caseId: order.caseId,
      row: nextRow,
      part: order.part,
      quantity: order.quantity,
      cost: order.cost,
      totalCost: order.totalCost,
      totalSelling: order.totalSelling,
      warranty: order.warranty,
      completed: false
    };

    // Reserve the row before writing.
    props.setProperty(key, JSON.stringify(record));
  }

  if (record.row > ledger.getMaxRows()) {

    ledger.insertRowsAfter(
      ledger.getMaxRows(),
      record.row - ledger.getMaxRows()
    );
  }

  const target = ledger.getRange(record.row, 1, 1, 6);

  const existing = target.getValues()[0];

  if (existing.some(v => v !== '')) {

    if (
      existing[0] !== order.client ||
      String(existing[1]) !== order.caseId ||
      existing[3] !== order.part ||
      Number(existing[4]) !== order.totalCost ||
      Number(existing[5]) !== order.totalSelling
    ) {
      throw Error('Reserved ledger row contains different data');
    }

  } else {

    target.setValues([[
      order.client,
      order.caseId,
      order.orderDate,
      njCostSafeText_(order.part),
      order.totalCost,
      order.totalSelling
    ]]);

    SpreadsheetApp.flush();
  }

  return record;
}


// ==========================================
// PROCESS INTERNAL ORDERS
// ==========================================

function syncInternalOrders() {

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {

    const { source, vendor, ledger } = njCostSheets_();

    const props = PropertiesService.getScriptProperties();

    const entries = pricingTabs_().flatMap(tab=>tab.getLastRow()<2?[]:
      tab.getRange(2,1,tab.getLastRow()-1,14).getValues().map((d,i)=>({d,vendor:tab,vendorRow:i+2})));
    const njGroups = Object.create(null);
    const blockedCases = new Set();
    const seenIds = new Set();

    // ======================================
    // READ ALL VENDOR ORDERS
    // ======================================

    for(const {d,vendor,vendorRow} of entries){
     const requestId = String(d[11] || '').trim();

const caseId = String(d[12] || '').trim();

const client = String(d[13] || '')
  .trim()
  .toUpperCase();

      try {

        if (!['Order Requested','Order Placed'].includes(d[7]) || !d[8]) {

          // Do not submit partial pricing while another
          // linked spare part is still awaiting an order.
          if (client==="NJ" && caseId && d[0]) {
            blockedCases.add(caseId);
          }

          continue;
        }
if (!['NJ', 'B2C'].includes(client)) {
  throw Error('Invalid or missing client at row ' + vendorRow);
}

        // ==================================
        // B2C ORDER
        // ==================================

        if (client === 'B2C') {

          const order = njBuildCostOrder_(d, 'B2C', caseId);

          const id = njB2COrderKey_(
            vendor,
            vendorRow,
            d
          );

          const key = 'NJ_COST_ORDER_' + id;

          const record = njSaveCostOrder_(
            ledger,
            props,
            key,
            order
          );

          record.completed = true;

          props.setProperty(key, JSON.stringify(record));

          Logger.log('B2C order processed: ' + id);

          // No NewJaisa master update.
          continue;
        }

        // ==================================
        // NEWJAISA ORDER
        // ==================================

      if (!caseId) {
  throw Error('Missing Case ID at vendor row ' + vendorRow);
}

if (!requestId) {
  throw Error('Missing NJ Request ID at vendor row ' + vendorRow);
}

        if (seenIds.has(requestId)) {
          throw Error('Duplicate Request ID: ' + requestId);
        }

        seenIds.add(requestId);

        const order = njBuildCostOrder_(
          d,
          'NJ',
          caseId
        );

        const key = 'NJ_COST_ORDER_' + requestId;

        const masterRow = njFindCase_(source, caseId);

        if (
          source.getRange(masterRow, 7).getDisplayValue().trim()
          !== String(d[1]).trim()
        ) {
          throw Error('Model mismatch: ' + caseId);
        }

        if (!njGroups[caseId]) {
          njGroups[caseId] = [];
        }

        njGroups[caseId].push({
          key: key,
          order: order
        });

      } catch (e) {

        if (caseId) {
          blockedCases.add(caseId);
        }

        Logger.log(
          'Vendor row ' + vendorRow + ': ' + e.message
        );
      }
    }


    // ======================================
    // PROCESS ALL NEWJAISA CASES
    // ======================================

    for (const caseId of Object.keys(njGroups)) {

      try {

        const group = njGroups[caseId];

        const masterRow = njFindCase_(source, caseId);

        const old = source.getRange(masterRow, 26, 1, 4)
  .getValues()[0];

        const caseStatus = source
  .getRange(masterRow, 31)
          .getDisplayValue()
          .trim()
          .toUpperCase();

        const allCompleted = group.every(item => {

          const saved = JSON.parse(
            props.getProperty(item.key) || 'null'
          );

          return saved && saved.completed;
        });

        if (allCompleted) continue;

        if (old[2] || old[3] || ['CLOSED','FAILED'].includes(caseStatus) || ['CLOSED','FAILED'].includes(source.getRange(masterRow,20).getDisplayValue().trim().toUpperCase())) {

          // The order is real: always record it for the claim sheet.
          // Only the master pricing and approval request are skipped.
          for (const item of group) {
            const record = njSaveCostOrder_(ledger, props, item.key, item.order);
            record.completed = true;
            props.setProperty(item.key, JSON.stringify(record));
          }

          Logger.log(
            'Order saved; approval already sent/received or case closed: ' + caseId
          );
          continue;
        }

        // Save each requested spare part separately.
        const records = [];

        for (const item of group) {

          const record = njSaveCostOrder_(
            ledger,
            props,
            item.key,
            item.order
          );

          records.push({
            key: item.key,
            record: record
          });
        }

        // Wait for every linked spare part before
        // updating the master pricing.
        if (blockedCases.has(caseId)) {

          Logger.log(
            'Waiting for remaining spare parts: ' + caseId
          );

          continue;
        }

        // Include previously recorded orders for this case.
        const allProperties = props.getProperties();

        const caseRecords = Object.keys(allProperties)
          .filter(k => k.startsWith('NJ_COST_ORDER_'))
          .map(k => ({
            key: k,
            record: JSON.parse(allProperties[k])
          }))
         .filter(item =>
  item.record.caseId === caseId &&
  (item.record.client === 'NJ' || !item.record.client) &&
  !item.key.startsWith('NJ_COST_ORDER_B2C_')
)
          .sort((a, b) =>
            a.record.row - b.record.row
          );

        // Aggregate all spare parts.
        const totalSelling = njCostRound_(
          caseRecords.reduce(
            (sum, item) =>
              sum + Number(item.record.totalSelling),
            0
          )
        );

        const details = caseRecords.map(item => {

          const r = item.record;

          const unitSelling = njCostRound_(
            r.totalSelling / r.quantity
          );

          return (
            r.part + ' — ' +
            r.quantity + ' unit(s) — ₹' +
            unitSelling + ' per unit — ' +
            r.warranty + ' warranty'
          );

        }).join('\n');

        const previousRecords = caseRecords.filter(
          item => item.record.completed
        );

        const previousTotal = njCostRound_(
          previousRecords.reduce(
            (sum, item) =>
              sum + Number(item.record.totalSelling),
            0
          )
        );

        const previousDetails = previousRecords.map(item => {

          const r = item.record;

          return (
            r.part + ' — ' +
            r.quantity + ' unit(s) — ₹' +
            njCostRound_(r.totalSelling / r.quantity) +
            ' per unit — ' +
            r.warranty + ' warranty'
          );

        }).join('\n');

        const masterEmpty =
          old[0] === '' && old[1] === '';

        const matchesPrevious =
          previousRecords.length > 0 &&
          Number(old[0]) === previousTotal &&
          String(old[1]) === previousDetails;

        const matchesCurrent =
          Number(old[0]) === totalSelling &&
          String(old[1]) === details;

        if (
          !masterEmpty &&
          !matchesPrevious &&
          !matchesCurrent
        ) {
          throw Error(
            'Existing master pricing differs from recorded orders'
          );
        }

        // Update NewJaisa master:
        // Z = Cost
        // AA = Spare part details

       source.getRange(masterRow, 26, 1, 3)
  .setValues([[
    totalSelling,
    details,
    'SEND'
  ]]);

SpreadsheetApp.flush();

        // Mark all case orders as completed.
        for (const item of caseRecords) {

          item.record.completed = true;

          props.setProperty(
            item.key,
            JSON.stringify(item.record)
          );
        }

        Logger.log(
          'NJ case processed: ' + caseId +
          ' | Total selling: ₹' + totalSelling
        );

      } catch (e) {

        Logger.log(
          'Case ' + caseId + ': ' + e.message
        );
      }
    }

   } finally {
    lock.releaseLock();
  }

  // Process pending approval emails.
  // (That function exists only in the master sheet project.)
  if (typeof retryPendingApprovalRequests === 'function') {
    retryPendingApprovalRequests();
  }
}

function njTestSheets_() {

  const SOURCE_ID =
    '1AAHc2aYU4iE2_4ok2qzlsgs1KmnU5thESW75kgXi3p4';

  const VENDOR_ID =
    '1tImokPvZG-yGFQfJwTHB78-7ZXp0eCWp3BoxZoimYr0';

  const SOURCE_TAB = 'Sheet1';
  const VENDOR_GID = 0;

  const source = SpreadsheetApp
    .openById(SOURCE_ID)
    .getSheetByName(SOURCE_TAB);

  const vendor = pricingTabs_()[0];
  if (!source) {
    throw Error('NewJaisa master sheet not found');
  }

  if (!vendor) {
    throw Error('Vendor quotation sheet not found');
  }

  return { source, vendor };
}
function checkMasterHeaders() {

  const { source } = njTestSheets_();

  Logger.log('Spreadsheet: ' + source.getParent().getName());
  Logger.log('Sheet: ' + source.getName());

  const headers = source.getRange(
    1, 1, 1, source.getLastColumn()
  ).getDisplayValues()[0];

  headers.forEach((header, index) => {

    let n = index + 1;
    let column = '';

    while (n > 0) {
      n--;
      column = String.fromCharCode(65 + n % 26) + column;
      n = Math.floor(n / 26);
    }

    Logger.log(
      column + ' (' + (index + 1) + '): ' +
      JSON.stringify(header)
    );

  });
}
function pricingTabs_(){
 const b=SpreadsheetApp.openById('1tImokPvZG-yGFQfJwTHB78-7ZXp0eCWp3BoxZoimYr0');
 return [1,2,3,4].map(i=>{
   const t=b.getSheetByName('Vendor '+i);
   if(!t || t.getRange(1,1,1,14).getDisplayValues()[0].join('|')!=='Spare Part|Model Number|Quantity|Cost Price|Warranty|Remarks|Order Action|Status|Order Date|Quotation Notified At|Order Notified At|Request ID|Case ID|Client') throw Error('Check Vendor '+i);
   return t;
 });
}
