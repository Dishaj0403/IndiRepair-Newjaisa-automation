
const NJ_TEST_VENDOR = Object.freeze({
  SOURCE_ID: '1AAHc2aYU4iE2_4ok2qzlsgs1KmnU5thESW75kgXi3p4',
  VENDOR_ID: '1tImokPvZG-yGFQfJwTHB78-7ZXp0eCWp3BoxZoimYr0',
  SOURCE_TAB: 'Sheet1',
  VENDOR_GID: 0
});

const NJ_VENDOR_CLIENTS = [
  'NJ', 'BIS', 'ED', 'B2C'
];

const NJ_VENDOR_HEADERS = [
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
];


// ==========================================
// SPREADSHEET CONNECTION
// ==========================================

function njTestSheets_() {

  const c = CLIENT_CONFIG;

  if (
    c.MODE !== 'LIVE' ||
    c.LIVE_APPROVED !== true ||
    c.FROM !== 'disha.indirepair@gmail.com' ||
    c.PROPERTY_PREFIX !== 'NJTEST_'
  ) {
    throw new Error(
      'Isolated live test configuration required.'
    );
  }

  const active = SpreadsheetApp.openById(
    NJ_TEST_VENDOR.SOURCE_ID
  );

  const source = active.getSheetByName(
    NJ_TEST_VENDOR.SOURCE_TAB
  );

  const vendor = vendorTabsV4_()[0];
  if (!source || !vendor) {
    throw new Error('Source or vendor tab missing.');
  }

  return {source, vendor};
}


// ==========================================
// HEADER LOOKUP
// ==========================================

function njHeaderColumn_(sheet, name) {

  const headers = sheet.getRange(
    1, 1, 1, sheet.getLastColumn()
  ).getDisplayValues()[0];

  const matches = headers.map((h, i) =>
    h.trim().toLowerCase() ===
    name.trim().toLowerCase()
      ? i + 1 : 0
  ).filter(Boolean);

  if (matches.length !== 1) {
    throw new Error(
      'Missing or duplicate header: ' + name
    );
  }

  return matches[0];
}


// ==========================================
// VENDOR SHEET STRUCTURE
// ==========================================

function njTestVendorColumns_(sheet, setup) {

  if (sheet.getMaxColumns() < 14 && setup) {

    sheet.insertColumnsAfter(
      sheet.getMaxColumns(),
      14 - sheet.getMaxColumns()
    );

  }

  if (sheet.getLastRow() === 0 && setup) {

    sheet.getRange(1, 1, 1, 14)
      .setValues([NJ_VENDOR_HEADERS]);

  }

  const headers = sheet.getRange(
    1, 1, 1, 14
  ).getDisplayValues()[0];

  // Validate existing columns before migration.

  for (let i = 0; i < 14; i++) {

    if (
      headers[i] &&
      headers[i].trim().toLowerCase() !==
      NJ_VENDOR_HEADERS[i].toLowerCase()
    ) {

      throw new Error(
        'Vendor header mismatch in column ' +
        (i + 1)
      );

    }

    if (i < 12 && !headers[i]) {

      throw new Error(
        'Existing vendor header missing: ' +
        NJ_VENDOR_HEADERS[i]
      );

    }

  }

  if (setup) {

    sheet.getRange(1, 13, 1, 2)
      .setValues([['Case ID', 'Client']]);

  } else if (!headers[12] || !headers[13]) {

    throw new Error(
      'Run setupTestVendorQuotation first.'
    );

  }

  return [1, 2, 3, 13, 14];
}


// ==========================================
// CONNECTION TEST
// ==========================================

function testSourceConnection() {

  const {source, vendor} = njTestSheets_();

  Logger.log(
    'Source connected: ' + source.getName()
  );

  Logger.log(
    'Vendor connected: ' + vendor.getName()
  );

}


// ==========================================
// ONE-TIME SETUP
// ==========================================

function setupTestVendorQuotation() {

  const {source, vendor} = njTestSheets_();

  validateLayout_(source);
  for(const vendor of vendorTabsV4_()){
  njTestVendorColumns_(vendor, true);

  const quotationCol = njHeaderColumn_(
    source, 'Vendor Quotation'
  );

  source.getRange(
    2,
    quotationCol,
    source.getMaxRows() - 1,
    1
  ).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(
        ['Get Quotation'], true
      )
      .setAllowInvalid(false)
      .build()
  );

  vendor.getRange('N2:N').setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(
        NJ_VENDOR_CLIENTS, true
      )
      .setAllowInvalid(false)
      .build()
  );

  vendor.getRange('M2:M').setNumberFormat('@');
  vendor.getRange('L2:L').setNumberFormat('@');

  vendor.setFrozenRows(1);

  }
  // Install manual-entry trigger on vendor sheet.

  ScriptApp.getProjectTriggers()
    .filter(t =>
      t.getHandlerFunction() ===
      'handleNJManualVendorEntry'
    )
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger(
    'handleNJManualVendorEntry'
  )
    .forSpreadsheet(NJ_TEST_VENDOR.VENDOR_ID)
    .onEdit()
    .create();

  Logger.log(
    'Common vendor quotation setup complete.'
  );

}


// ==========================================
// AUTOMATED NEWJAISA QUOTATION
// ==========================================

function handleNJVendorQuotationEdit_(e) {

  if (!e || !e.range) return false;

  const r = e.range;
  const s = r.getSheet();

  if (
    s.getParent().getId() !==
      NJ_TEST_VENDOR.SOURCE_ID ||
    s.getName() !== NJ_TEST_VENDOR.SOURCE_TAB ||
    r.getRow() < 2 ||
    r.getNumRows() !== 1 ||
    r.getNumColumns() !== 1
  ) {
    return false;
  }

  const quotationCol = njHeaderColumn_(
    s, 'Vendor Quotation'
  );

  if (
    ![quotationCol,quotationCol+1].includes(r.getColumn())
  ) return false;
  try {
    const {source} = njTestSheets_();
    const selected = val_(source,r.getRow(),quotationCol+1);
    const ticketId = val_(source,r.getRow(),3);
    const tabs = vendorTabsV4_();
    const prior = ticketId && tabs.find(t=>tabRowsV4_(t,true).some(d=>d[12].trim()===ticketId && d[13]==='NJ'));
    if(prior && prior.getName()!==selected){
      source.getRange(r.getRow(),quotationCol+1).setValue(prior.getName());
      throw Error('Already routed to '+prior.getName()+'. Review existing requests first.');
    }
    if(val_(source,r.getRow(),quotationCol)!=='Get Quotation') return true;
    const vendor = tabs.find(t=>t.getName()===selected);
    if(!vendor) throw Error('Select Vendor 1 to Vendor 4 in W to complete the request.');
    // Reuse the main automation's lock helper
    // to avoid nested script-lock conflicts.

    const lock = getLock_(15000);

    if (!lock) {
      throw new Error('Automation busy. Retry.');
    }

    try {

      njTestVendorColumns_(vendor, false);

      const row = r.getRow();

      const read = name => source.getRange(
        row, njHeaderColumn_(source, name)
      ).getDisplayValue().trim();

      const ticket = read('Ticket Number');

      const model = read(
        'Item Model/Description'
      );

      const rawQty = read('Quantity');

      const qty = rawQty === ''
        ? 1 : Number(rawQty);

      if (
        !ticket ||
        !model ||
        !Number.isSafeInteger(qty) ||
        qty < 1
      ) {
        throw new Error(
          'Case ID, model and valid quantity required.'
        );
      }

      if (read('Vendor Quotation') !==
          'Get Quotation') return true;

      // Do not procure parts for terminal cases.

      if (terminalState_(
        read('Status'),
        read('Case Status')
      )) {
        throw new Error(
          'Cannot request parts for a terminal case.'
        );
      }

const parts = detectTestSparePart_(
  read('Suspected Issue'),
  read('First Level Troubleshooting'),
  ''
);
// No keyword matched: the row is still added, for a person to set the part.
const unidentified = parts.length === 1 && parts[0] === 'Miscellaneous';

const props =
  PropertiesService.getScriptProperties();

const existing = vendor.getLastRow() > 1
  ? vendor.getRange(
      2, 1, vendor.getLastRow() - 1, 14
    ).getDisplayValues()
  : [];

const created = [];
const skipped = [];

for (const part of parts) {

  const key =
    'NJTEST_VENDOR_REQUEST_' +
    Utilities.base64EncodeWebSafe(
      JSON.stringify([
        ticket, model, part, qty
      ])
    );

  const duplicate = existing.some(d =>
    d[12].trim() === ticket &&
    d[13] === 'NJ' &&
    d[0] === part &&
    d[1] === model &&
    Number(d[2]) === qty
  );

  if (duplicate || props.getProperty(key)) {
    skipped.push(part);
    continue;
  }

  const id =
    'VTEST-' + Utilities.getUuid();

  const values = Array(14).fill('');

  values[0] = part;
  values[1] = safeTestVendorText_(model);
  values[2] = qty;
  // The vendor is not messaged until someone knows which part is needed.
  values[9] = unidentified ? 'Check part first' : 'WA_PENDING_'+Date.now();
  if (unidentified) {
    values[5] = safeTestVendorText_(
      'CHECK PART: ' + read('Suspected Issue').slice(0, 200)
    );
  }
  values[11] = id;
  values[12] = safeTestVendorText_(ticket);
  values[13] = 'NJ';

  props.setProperty(
    'NJTEST_LINK_' + id,
    ticket
  );

  vendor.appendRow(values);

  SpreadsheetApp.flush();

  props.setProperty(key, 'YES');

  created.push(part);
}

source.getRange(row,quotationCol).clearContent().clearNote();
const messages = [];

if (created.length) {
  messages.push(
    'Quotation requested: ' +
    created.join(', ')
  );
}

if (created.length && unidentified) {
  messages.push(
    'Part not recognised. Set the correct part in ' + vendor.getName()
  );
}

if (skipped.length) {
  messages.push(
    'Already requested: ' +
    skipped.join(', ')
  );
}

s.getParent().toast(
  messages.join(' | '),
  'Vendor Quotation',
  10
);

    } finally {

      lock.releaseLock();

    }

  } catch (err) {

    // Stays on the cell and in Automation_Log; the pop-up alone was easy to miss.
    s.getRange(r.getRow(), quotationCol)
      .setNote('Not sent to vendor: ' + error_(err));
    njNotice_('Vendor quotation', 'FAILED', val_(s, r.getRow(), 3), error_(err));

  }

  return true;

}


// ==========================================
// MANUAL VENDOR ENTRY
// ==========================================

function handleNJManualVendorEntry(e) {

  if (!e || !e.range) return;

  const range = e.range;
  const sheet = range.getSheet();

  if (
    sheet.getParent().getId() !==
      NJ_TEST_VENDOR.VENDOR_ID ||
    !V4_NAMES.includes(sheet.getName()) ||
    range.getLastRow() < 2
  ) return;

  const lock = LockService.getScriptLock();

  if (!lock.tryLock(15000)) {
    throw new Error('Automation busy. Retry.');
  }

  try {

    njTestSheets_();

    if(!vendorTabsV4_().some(t=>t.getSheetId()===sheet.getSheetId())) return;
    njTestVendorColumns_(sheet, false);

    const firstRow = Math.max(
      2, range.getRow()
    );

    for (
      let row = firstRow;
      row <= range.getLastRow();
      row++
    ) {

      try {

        njRegisterManualVendorRow_(sheet, row);

      } catch (err) {

        sheet.getRange(row, 12)
          .setNote(err.message);

        Logger.log(
          'Manual entry row ' + row +
          ': ' + err.message
        );

      }

    }

  } finally {

    lock.releaseLock();

  }

}


function njRegisterManualVendorRow_(sheet, row) {

  const d = sheet.getRange(
    row, 1, 1, 14
  ).getDisplayValues()[0];

  // Order Requested / Order Placed typed by hand: the order already exists.
  const handPlaced = ['order requested', 'order placed'].includes(norm_(d[7]));

  // Already registered: never generate another ID.

  if (d[11].trim()) {
    if (handPlaced && !d[8]) {
      sheet.getRange(row, 9).setValue(new Date());
      if (!d[10]) sheet.getRange(row, 11).setValue('Placed manually');
    }
    return;
  }

  const part = d[0].trim();
  let model = d[1].trim();
  const qty = Number(d[2]);
  const caseId = ticket_(d[12]); // "#35055" and "Case 35055" are the same case
  if (caseId && caseId !== d[12].trim()) sheet.getRange(row, 13).setValue(caseId);
  const client = d[13].trim().toUpperCase();

  // Wait until Shubham completes the entry.

  if (
    !part ||
    (!model && client !== 'NJ') || // NJ: taken from the master case
    !d[2].trim() ||
    !caseId ||
    !client
  ) return;

  if (!NJ_VENDOR_CLIENTS.includes(client)) {

    throw new Error('Invalid client abbreviation.');

  }

  if (!Number.isSafeInteger(qty) || qty < 1) {

    throw new Error('Invalid quantity.');

  }

  if (!NJ_TEST_ALLOWED_PARTS.includes(part)) {

    throw new Error('Invalid spare part category.');

  }

  // Place Order may be chosen before Case ID / Client are filled in.
  if ((d[7] && !handPlaced) || (d[8] && !handPlaced) || d[9] || d[10]) {

    throw new Error(
      'Register quotation before placing order.'
    );

  }

  const id =
    'VTEST-MANUAL-' + Utilities.getUuid();

  const props =
    PropertiesService.getScriptProperties();

  // Manual NJ entries are linked only after
  // confirming the actual master case and model.

  if (client === 'NJ') {

    const {source} = njTestSheets_();

    const masterRow = njFindCase_(
      source, caseId
    );

    const masterModel = source.getRange(
      masterRow,
      njHeaderColumn_(
        source, 'Item Model/Description'
      )
    ).getDisplayValue().trim();

    // An order already placed by hand may be recorded after the case is closed.
    if(!handPlaced && terminalState_(val_(source,masterRow,20),val_(source,masterRow,31))) throw Error('Terminal case.');
    if (!masterModel) throw new Error('Model is blank in the master sheet for case ' + caseId);

    // Ordered directly here: the master sheet follows, matched by Case ID.
    const route=source.getRange(masterRow,23), routed=route.getDisplayValue().trim();
    if(routed && routed!==sheet.getName()) throw Error('Master already has '+routed+' for this case.');
    if(!routed) route.setValue(sheet.getName());

    if (masterModel !== model) {
      sheet.getRange(row, 2).setValue(safeTestVendorText_(masterModel))
        .setNote('Model taken from the master sheet' + (model ? '. Typed: ' + model : ''));
      model = masterModel;
    }

    props.setProperty(
      'NJTEST_LINK_' + id,
      caseId
    );

  }

  const raw = sheet.getRange(row, 1, 1, 14).getValues()[0];
  const chosen = d[6].trim() === 'Place Order';
  const priced = typeof raw[3] === 'number' && raw[3] > 0 && d[4].trim();
  let note = '';

  if (handPlaced) {
    // Vendor was already told by phone or in person: no WhatsApp.
    if (!d[8]) sheet.getRange(row, 9).setValue(new Date());
    sheet.getRange(row, 10,1,3).setValues([['Placed manually','Placed manually',id]]);
    if (!priced) note = 'Fill Cost Price and Warranty so this order reaches the internal cost sheet.';
  } else if (chosen && priced) {
    // Same result as the vendor project's Place Order handler.
    sheet.getRange(row, 8, 1, 5).setValues([[
      'Order Requested', new Date(), 'Skipped after order', 'WA_PENDING_' + Date.now(), id
    ]]);
    sheet.getRange(row, 7).clearNote();
  } else {
    sheet.getRange(row, 10,1,3).setValues([['WA_PENDING_'+Date.now(),'',id]]);
    if (chosen) note = 'Fill Cost Price and Warranty, then clear Order Action and select Place Order again.';
  }
  if (note) sheet.getRange(row, 12).setNote(note);
  else sheet.getRange(row, 12).clearNote();

  SpreadsheetApp.flush();

  Logger.log(
    'Manual quotation registered: ' +
    client + ' | ' + caseId + ' | ' + id
  );

}


// ==========================================
// SPARE PART DETECTION
// ==========================================

const NJ_TEST_ALLOWED_PARTS = [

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

];

const NJ_TEST_PART_RULES = [

  {
    part: 'Keyboard',
    pattern: /\b(keyboard|keypad|typing issue|keys? (?:not working|stuck|malfunctioning))\b/i
  },

  {
    part: 'Battery',
    pattern: /\b(battery|low backup|poor backup|battery backup)\b/i
  },

  {
    part: 'Fan',
    pattern: /\b(fan|cooling fan)\b/i
  },

  {
    part: 'Touchpad',
    pattern: /\b(touchpad|touch pad|trackpad|track pad)\b/i
  },

  {
    part: 'Camera',
    pattern: /\b(camera|webcam|web cam)\b/i
  },

  {
    part: 'RAM',
    pattern: /\b(ram|memory failure|memory error|memory module)\b/i
  },

  {
    part: 'SSD',
    pattern: /\b(ssd|solid state drive)\b/i
  },

  {
    part: 'Display',
    pattern: /\b(broken screen|cracked screen|damaged screen|screen flickering|display flickering|broken display|damaged display|display lines|screen lines|lcd damage|broken lcd|damaged lcd|display failure|(?:display|screen) flicker|lines? on (?:the )?(?:display|screen))\b/i
  },

  {
    part: 'Body Replacement',
    pattern: /\b(hinge|broken body|body damage|damaged body|body replacement|broken casing|broken panel)\b/i
  }

];


function detectTestSparePart_(
  issue,
  troubleshooting,
  manualPart
) {

  const manual = String(
    manualPart || ''
  ).trim();

  const manualMatch =
    NJ_TEST_ALLOWED_PARTS.find(
      part =>
        part.toLowerCase() ===
        manual.toLowerCase()
    );

  if (manualMatch) return [manualMatch];

  const text = (
    String(issue || '') +
    ' ' +
    String(troubleshooting || '')
  ).toLowerCase();

  if (
    /\b(working fine|working normally|no fault found|not faulty|issue resolved|no replacement|software issue|not required|no issue)\b/i
      .test(text)
  ) {

    throw new Error(
      'Issue may be resolved or ambiguous. ' +
      'Verify required spare part.'
    );

  }

  const matches = NJ_TEST_PART_RULES
    .filter(rule => rule.pattern.test(text))
    .map(rule => rule.part);

  if (
    matches.includes('SSD') &&
    /\b(hdd|hard disk|hard drive)\b/i.test(text)
  ) {

    throw new Error(
      'Both HDD and SSD mentioned.'
    );

  }

  if (matches.length === 0) {

    return ['Miscellaneous'];

  }

return [...new Set(matches)];


}


// ==========================================
// SAFE SHEET TEXT
// ==========================================

function safeTestVendorText_(value) {

  const text = String(value || '').trim();

  if (/^[=+\-@]/.test(text)) {

    return "'" + text;

  }

  return text;

}


// ==========================================
// RECOVER EXISTING NEWJAISA CASE IDS
// ==========================================

function backfillNJVendorCaseIds() {

  const {vendor} = njTestSheets_();

  njTestVendorColumns_(vendor, false);

  const props =
    PropertiesService.getScriptProperties();

  const lock = LockService.getScriptLock();

  lock.waitLock(30000);

  try {

    for (
      let row = 2;
      row <= vendor.getLastRow();
      row++
    ) {

      const d = vendor.getRange(
        row, 1, 1, 14
      ).getDisplayValues()[0];

      const id = d[11].trim();

      if (!id) continue;

      const caseId = props.getProperty(
        'NJTEST_LINK_' + id
      );

      if (!caseId) continue;

      if (
        (d[12] && d[12] !== caseId) ||
        (d[13] && d[13] !== 'NJ')
      ) {

        Logger.log(
          'Conflicting existing row: ' + row
        );

        continue;

      }

      vendor.getRange(row, 13, 1, 2)
        .setValues([[caseId, 'NJ']]);

    }

  } finally {

    lock.releaseLock();

  }

}


// ==========================================
// KEYWORD DETECTION TEST
// ==========================================

function testKeywordDetection() {

  const samples = [

    ['Keyboard malfunctioning', 'Keyboard'],
    ['Battery backup is low', 'Battery'],
    ['Fan making noise', 'Fan'],
    ['Touchpad not working', 'Touchpad'],
    ['Webcam not working', 'Camera'],
    ['RAM failure', 'RAM'],
    ['SSD not detected', 'SSD'],
    ['Screen flickering', 'Display'],
    ['Laptop hinge broken', 'Body Replacement']

  ];

  let passed = 0;

  samples.forEach(sample => {

    try {

      const result = detectTestSparePart_(
        sample[0], '', ''
      );

      const success = result.includes(sample[1]);

      if (success) passed++;

      Logger.log(
        (success ? 'PASS' : 'FAIL') +
        ' | ' + sample[0] +
        ' -> ' + result
      );

    } catch (err) {

      Logger.log(
        'FAIL | ' + sample[0] +
        ' | ' + err.message
      );

    }

  });

  Logger.log(
    'Tests passed: ' +
    passed + '/' + samples.length
  );

}

// ==========================================
// VENDOR BATCH APPROVAL SAFETY CHECK
// ==========================================

function njPendingBatch_(ticket) {

  const caseId = String(ticket || '').trim();

  if (!caseId) {
    throw new Error('Missing Case ID.');
  }

  const rows = vendorRowsV4_(true);
  const props =
    PropertiesService.getScriptProperties();

  const matchingOrders = rows.filter(d => {

    const requestId = d[11].trim();
    const vendorCase = d[12].trim();
    const client = d[13].trim().toUpperCase();

    const linkedCase = requestId
      ? props.getProperty(
          'NJTEST_LINK_' + requestId
        )
      : '';

    if (client && client !== 'NJ') {
      return false;
    }

    return (
      (client === 'NJ' && vendorCase === caseId) ||
      linkedCase === caseId
    );

  });

  if (matchingOrders.length === 0) {
    return false;
  }

  return matchingOrders.some(d => {

    const status = d[7].trim().toLowerCase();

    const validStatuses = [
      'order requested',
      'order placed'
    ];

    return (
      !validStatuses.includes(status) ||
      !d[8].trim() ||
      !d[11].trim() ||
      !d[3].trim() ||
      !d[4].trim()
    );

  });

}
