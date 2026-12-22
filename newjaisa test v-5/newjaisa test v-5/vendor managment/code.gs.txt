
const VENDOR_CONFIG = Object.freeze({

  SPREADSHEET_ID:
    '1tImokPvZG-yGFQfJwTHB78-7ZXp0eCWp3BoxZoimYr0',

  SHEET_GID: 0,

  CLIENTS: ['NJ', 'BIS', 'ED', 'B2C'],

  HEADERS: [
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
    'Request ID',
    'Case ID',
    'Client'
  ],

  PARTS: [
    'Battery',
    'Fan',
    'Keyboard',
    'Touchpad',
    'Camera',
    'RAM',
    'SSD',
    'Display',
    'Body Replacement',
    'Miscellaneous'
  ]

});


// ==========================================
// CONNECT VENDOR SHEET
// ==========================================

const TABS_V4 = ['Vendor 1','Vendor 2','Vendor 3','Vendor 4'];
function vendorTabs_(setup){
  const book=SpreadsheetApp.openById(VENDOR_CONFIG.SPREADSHEET_ID);
  const old=setup && book.getSheets().find(t=>t.getSheetId()===0);
  if(setup && old && old.getName()!=='Vendor 1'){
    if(book.getSheetByName('Vendor 1') || TABS_V4.includes(old.getName())) throw Error('Resolve Vendor 1 legacy tab conflict.');
    if(old.getLastRow() && old.getRange('A1').getDisplayValue().trim()!=='Spare Part') throw Error('Check original tab before migration.');
    old.setName('Vendor 1');
  }
  return TABS_V4.map(name=>{
    const t=book.getSheetByName(name)||(setup && book.insertSheet(name));
    if(!t) throw Error('Missing '+name);
    return t;
  });
}

function validateVendorHeaders_(sheet) {

  const headers = sheet.getRange(
    1, 1, 1, 14
  ).getDisplayValues()[0];

  VENDOR_CONFIG.HEADERS.forEach(
    (header, index) => {

      if (
        headers[index].trim().toLowerCase() !==
        header.toLowerCase()
      ) {

        throw new Error(
          'Header mismatch in column ' +
          (index + 1) +
          '. Expected: ' + header
        );

      }

    }
  );

}


// ==========================================
// ONE-TIME VENDOR SETUP
// ==========================================

function setupVendorManagement() {

  for(const sheet of vendorTabs_(true)){

  if (sheet.getMaxColumns() < 14) {

    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      14 - sheet.getMaxColumns()
    );

  }

  if (sheet.getLastRow() === 0) {

    sheet.getRange(1, 1, 1, 14)
      .setValues([VENDOR_CONFIG.HEADERS]);

  } else {

    const headers = sheet.getRange(
      1, 1, 1, 14
    ).getDisplayValues()[0];

    for (let i = 0; i < 14; i++) {

      if (
        headers[i] &&
        headers[i].trim().toLowerCase() !==
          VENDOR_CONFIG.HEADERS[i].toLowerCase()
      ) {

        throw new Error(
          'Existing header conflict: ' +
          VENDOR_CONFIG.HEADERS[i]
        );

      }

      if (i < 12 && !headers[i]) {

        throw new Error(
          'Missing existing header: ' +
          VENDOR_CONFIG.HEADERS[i]
        );

      }

    }

    sheet.getRange(1, 13, 1, 2)
      .setValues([['Case ID', 'Client']]);

  }

  validateVendorHeaders_(sheet);

  // Spare part dropdown.

  sheet.getRange('A2:A')
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(
          VENDOR_CONFIG.PARTS, true
        )
        .setAllowInvalid(false)
        .build()
    );

  // Client dropdown.

  sheet.getRange('N2:N')
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(
          VENDOR_CONFIG.CLIENTS, true
        )
        .setAllowInvalid(false)
        .build()
    );

  // Place Order dropdown.

  sheet.getRange('G2:G')
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInList(
          ['Place Order'], true
        )
        .setAllowInvalid(false)
        .build()
    );

  // Formatting.

  sheet.getRange('L2:M')
    .setNumberFormat('@');

  sheet.getRange('D2:D')
    .setNumberFormat('₹#,##0.00');

  sheet.getRange('I2:K')
    .setNumberFormat(
      'dd/MM/yyyy HH:mm:ss'
    );

  sheet.setFrozenRows(1);

  }
  // Remove duplicate triggers belonging
  // to this order handler only.

  ScriptApp.getProjectTriggers()
    .filter(trigger =>
      trigger.getHandlerFunction() ===
      'handleVendorOrderEdit'
    )
    .forEach(trigger =>
      ScriptApp.deleteTrigger(trigger)
    );

  // Install vendor order placement trigger.

  ScriptApp.newTrigger(
    'handleVendorOrderEdit'
  )
    .forSpreadsheet(
      VENDOR_CONFIG.SPREADSHEET_ID
    )
    .onEdit()
    .create();

  Logger.log(
    'Vendor management setup complete.'
  );

  Logger.log(
    'Place Order trigger installed.'
  );

}


// ==========================================
// VENDOR EDIT HANDLER
// ==========================================

function handleVendorOrderEdit(e) {

  if (!e || !e.range) return;

  const range = e.range;
  const sheet = range.getSheet();

  if (
    sheet.getParent().getId() !==
      VENDOR_CONFIG.SPREADSHEET_ID ||
    !TABS_V4.includes(sheet.getName()) ||
    range.getRow() < 2
  ) return;

  // Only process edits to column G.

  if (
    range.getColumn() !== 7 ||
    range.getNumColumns() !== 1 ||
    range.getNumRows() !== 1
  ) return;

  if (
    range.getDisplayValue().trim() !==
      'Place Order'
  ) return;

  const lock = LockService.getScriptLock();

  lock.waitLock(30000);

  try {

    validateVendorHeaders_(sheet);

    processVendorOrder_(
      sheet,
      range.getRow()
    );

  } catch (error) {

    range.setNote(error.message);

    sheet.getParent().toast(
      error.message,
      'Order Error',
      10
    );

    Logger.log(error.message);

    throw error;

  } finally {

    lock.releaseLock();

  }

}


// ==========================================
// PROCESS PLACE ORDER
// ==========================================

function processVendorOrder_(sheet, row) {

  const d = sheet.getRange(
    row, 1, 1, 14
  ).getValues()[0];

  const display = sheet.getRange(
    row, 1, 1, 14
  ).getDisplayValues()[0];

  const part = display[0].trim();

  const model = display[1].trim();

  const quantity = Number(d[2]);

  const cost = Number(d[3]);

  const warranty = display[4].trim();

  const action = display[6].trim();

  const status = display[7].trim();

  let requestId = display[11].trim();

  const caseId = display[12].trim();

  const client = display[13]
    .trim()
    .toUpperCase();

  if (action !== 'Place Order') return;

  // Prevent duplicate orders.

  if (
    status === 'Order Requested' ||
    status === 'Order Placed'
  ) {

    sheet.getParent().toast(
      'Order already processed.'
    );

    return;

  }

  // Do not overwrite an existing order date
  // or a previously sent order notification.

  if (d[8] || d[10]) {

    throw new Error(
      'Existing order history found. ' +
      'Verify before placing another order.'
    );

  }

  // Validate spare part.

  if (!VENDOR_CONFIG.PARTS.includes(part)) {

    throw new Error(
      'Select a valid spare part.'
    );

  }

  if (!model) {

    throw new Error(
      'Model Number is required.'
    );

  }

  if (
    !Number.isSafeInteger(quantity) ||
    quantity < 1
  ) {

    throw new Error(
      'Enter a valid quantity.'
    );

  }

  if (
    typeof d[3] !== 'number' ||
    !Number.isFinite(cost) ||
    cost <= 0
  ) {

    throw new Error(
      'Enter a valid numeric Cost Price.'
    );

  }

  if (!warranty) {

    throw new Error(
      'Warranty is required. ' +
      'Enter No Warranty if applicable.'
    );

  }

  if (!caseId) {

    throw new Error(
      'Case ID is required in column M.'
    );

  }

  if (!VENDOR_CONFIG.CLIENTS.includes(client)) {

    throw new Error(
      'Select a valid Client in column N.'
    );

  }

  // Request IDs are generated by the
  // master project's quotation registration
  // automation.
  //
  // Do not generate another ID here because
  // NewJaisa case links are stored in the
  // master project's Script Properties.

if(!requestId) throw Error('Wait for master registration in L before placing an order.');
  const allIds=vendorTabs_(false).flatMap(t=>t.getLastRow()<2?[]:t.getRange(2,12,t.getLastRow()-1,1).getDisplayValues());
  const matches = allIds.filter(
    r => r[0].trim() === requestId
  );

  if (matches.length !== 1) {

    throw new Error(
      'Duplicate Request ID detected.'
    );

  }

  // Prevent overwriting unexpected statuses.

  const allowedStatuses = [
    '',
    'Quotation Requested',
    'Quotation Received',
    'Quotation Sent',
    'Quoted',
    'Pending'
  ];

  if (!allowedStatuses.includes(status)) {

    throw new Error(
      'Unexpected order status: ' + status
    );

  }

  // ========================================
  // PLACE ORDER
  // ========================================

  const orderDate = new Date();

  // H = Status
  // I = Order Date

  sheet.getRange(row, 8, 1, 2)
    .setValues([[
      'Order Requested',
      orderDate
    ]]);

  sheet.getRange(row,11).setValue('WA_PENDING_'+Date.now());
  sheet.getRange(row, 7)
    .clearNote();

  SpreadsheetApp.flush();

  // The existing InternalPricing.gs trigger
  // will now detect this order and save costs.
  //
  // The WhatsApp polling service can detect
  // Order Requested and notify the vendor.

  Logger.log(
    'Order requested successfully.'
  );

  Logger.log(
    'Request ID: ' + requestId
  );

  Logger.log(
    'Case ID: ' + caseId
  );

  Logger.log(
    'Client: ' + client
  );

  Logger.log(
    'Total procurement cost: ' +
    (cost * quantity)
  );

  sheet.getParent().toast(
    'Order requested: ' +
    client + ' | ' +
    caseId + ' | ' +
    part,
    'Success',
    5
  );

}


// ==========================================
// RETRY EXISTING PENDING ORDERS
// ==========================================

function processPendingVendorOrders() {

  const lock = LockService.getScriptLock();

  lock.waitLock(30000);

  const errors = [];

  try {

    for(const sheet of vendorTabs_(false)){
    validateVendorHeaders_(sheet);
    if (sheet.getLastRow() < 2) continue;

    for (
      let row = 2;
      row <= sheet.getLastRow();
      row++
    ) {

      const action = sheet.getRange(
        row, 7
      ).getDisplayValue().trim();

      const status = sheet.getRange(
        row, 8
      ).getDisplayValue().trim();

      if (action !== 'Place Order') continue;

      if (
        status === 'Order Requested' ||
        status === 'Order Placed'
      ) continue;

      try {

        processVendorOrder_(sheet, row);

      } catch (error) {

        const message =
          'Row ' + row + ': ' +
          error.message;

        sheet.getRange(row, 7)
          .setNote(message);

        Logger.log(message);

        errors.push(message);

      }

    }}

  } finally {

    lock.releaseLock();

  }

  if (errors.length) {

    throw new Error(
      errors.join('\n').slice(0, 3000)
    );

  }

}


// ==========================================
// CONNECTION TEST
// ==========================================

function testVendorConnection(){vendorTabs_(false).forEach(validateVendorHeaders_);}
