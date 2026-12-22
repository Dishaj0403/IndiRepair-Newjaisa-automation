const NJ_COST_ID =
  '1pZQBxsz2g6Xg3I9_ueivT7udhHk_m0ZqgWndVnSrzyQ';

const NJ_COST_HEADERS = [

  'Order ID',
  'Case ID',
  'Order Date',
  'Model Number',
  'Spare Part',
  'Quantity',
  'Cost Price per Unit',
  'Markup per Unit',
  'Selling Price per Unit',
  'Total Cost Price',
  'Total Selling Price',
  'Total Markup',
  'Warranty',
  'Remarks',
  'Master Updated',
  'Client',
  'Business Type',
  'Processing Status'

];


// ==========================================
// CLIENT-WISE MARKUP
// ==========================================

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

const NJ_CLIENT_MARKUPS = {

  NJ: NJ_MARKUP,

  // Configure after commercial confirmation.

  BIS: null,

  ED: null,

  // B2C does not require markup.

  B2C: null

};


// ==========================================
// CONNECT INTERNAL COST SHEET
// ==========================================

function njCostSheets_() {

  const {source, vendor} = njTestSheets_();

  const book = SpreadsheetApp.openById(
    NJ_COST_ID
  );

  const ledger =
    book.getSheetByName('Internal_Orders') ||
    book.insertSheet('Internal_Orders');

  if (ledger.getMaxColumns() < 18) {

    ledger.insertColumnsAfter(
      ledger.getMaxColumns(),
      18 - ledger.getMaxColumns()
    );

  }

  if (!ledger.getLastRow()) {

    ledger.getRange(1, 1, 1, 18)
      .setValues([NJ_COST_HEADERS])
      .setFontWeight('bold');

  } else {

    const h = ledger.getRange(
      1, 1, 1, 18
    ).getDisplayValues()[0];

    // Preserve existing A:O ledger structure.

    for (let i = 0; i < 15; i++) {

      if (h[i] !== NJ_COST_HEADERS[i]) {

        throw new Error(
          'Internal ledger header mismatch: ' +
          NJ_COST_HEADERS[i]
        );

      }

    }

    for (let i = 15; i < 18; i++) {

      if (
        h[i] &&
        h[i] !== NJ_COST_HEADERS[i]
      ) {

        throw new Error(
          'Internal ledger column conflict: ' +
          (i + 1)
        );

      }

    }

    ledger.getRange(1, 16, 1, 3)
      .setValues([[
        'Client',
        'Business Type',
        'Processing Status'
      ]]);

  }

  ledger.setFrozenRows(1);

  ledger.getRange('A2:B')
    .setNumberFormat('@');

  ledger.getRange('C2:C')
    .setNumberFormat('dd/MM/yyyy HH:mm:ss');

  ledger.getRange('G2:L')
    .setNumberFormat('₹#,##0.00');

  njTestVendorColumns_(vendor, false);

  // Validate master headers without assuming
  // that Cost is always in column W.

  [
    'Ticket Number',
    'Item Model/Description',
    'Cost',
    'Spare Part Details',
    'Approval Sent',
    'Approval Received',
    'Case Status',
    'Status'
  ].forEach(name => {

    njHeaderColumn_(source, name);

  });

  return {source, vendor, ledger};

}


// ==========================================
// ONE-TIME INTERNAL PRICING SETUP
// ==========================================

function setupInternalPricing() {

  njCostSheets_();

  ScriptApp.getProjectTriggers()
    .filter(t =>
      t.getHandlerFunction() ===
      'syncInternalOrders'
    )
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger(
    'syncInternalOrders'
  )
    .timeBased()
    .everyMinutes(1)
    .create();

  Logger.log(
    'Common internal pricing setup complete.'
  );

}


// ==========================================
// FIND NEWJAISA CASE
// ==========================================

function njFindCase_(sheet, id) {

  const ticketCol = njHeaderColumn_(
    sheet, 'Ticket Number'
  );

  if (sheet.getLastRow() < 2) {

    throw new Error('Master has no cases.');

  }

  const rows = sheet.getRange(
    2,
    ticketCol,
    sheet.getLastRow() - 1,
    1
  ).getDisplayValues();

  const hits = rows.map((r, i) =>
    r[0].trim() === String(id).trim()
      ? i + 2 : 0
  ).filter(Boolean);

  if (hits.length !== 1) {

    throw new Error(
      'Case missing or duplicated: ' + id
    );

  }

  return hits[0];

}


// ==========================================
// EXISTING BATTERY ORDER RECOVERY
// ==========================================

function linkExistingBatteryOrder() {

  const {source, vendor} = njCostSheets_();

  const d = vendor.getRange(
    2, 1, 1, 14
  ).getValues()[0];

  if (
    d[0] !== 'Battery' ||
    d[3] !== 400 ||
    d[7] !== 'Order Requested' ||
    !d[11]
  ) {

    throw new Error(
      'Existing order does not match expected battery quotation.'
    );

  }

  const row = njFindCase_(source, '33809');

  const model = source.getRange(
    row,
    njHeaderColumn_(
      source, 'Item Model/Description'
    )
  ).getDisplayValue();

  if (model !== String(d[1])) {

    throw new Error('Model mismatch.');

  }

  if (
    (d[12] && String(d[12]) !== '33809') ||
    (d[13] && d[13] !== 'NJ')
  ) {

    throw new Error(
      'Existing client or case ID conflict.'
    );

  }

  PropertiesService.getScriptProperties()
    .setProperty(
      'NJTEST_LINK_' + d[11],
      '33809'
    );

  vendor.getRange(2, 13, 1, 2)
    .setValues([['33809', 'NJ']]);

}


// ==========================================
// CLIENT PRICING CALCULATION
// ==========================================

function njCalculatePricing_(client, part, q, c) {

  const round = x =>
    Math.round(x * 100) / 100;

  const totalCost = round(c * q);

  // B2C: save procurement cost only.

  if (client === 'B2C') {

    return {

      markup: '',
      selling: '',
      totalCost: totalCost,
      totalSelling: '',
      totalMarkup: '',
      status: 'B2C COST SAVED'

    };

  }

  const rules = NJ_CLIENT_MARKUPS[client];

  // Bright / Edify: save cost until their
  // respective markup rules are configured.

  if (!rules) {

    return {

      markup: '',
      selling: '',
      totalCost: totalCost,
      totalSelling: '',
      totalMarkup: '',
      status: 'MARKUP RULES PENDING'

    };

  }

  if (
    !Object.prototype.hasOwnProperty.call(
      rules, part
    )
  ) {

    throw new Error(
      'Markup not configured for ' + part
    );

  }

  const markup = rules[part];

  const selling = round(c + markup);

  return {

    markup: markup,
    selling: selling,
    totalCost: totalCost,
    totalSelling: round(selling * q),
    totalMarkup: round(markup * q),
    status: 'PRICING CALCULATED'

  };

}


// ==========================================
// SYNC ALL VENDOR ORDERS
// ==========================================

function syncInternalOrders() {

  const lock = LockService.getScriptLock();

  lock.waitLock(30000);

  const errors = [];

  try {

    const {source, ledger} =
      njCostSheets_();

    const props =
      PropertiesService.getScriptProperties();

    for(const vendor of vendorTabsV4_()){
    if (vendor.getLastRow() < 2) continue;

    const rows = vendor.getRange(
      2,
      1,
      vendor.getLastRow() - 1,
      14
    ).getValues();

    const display = vendor.getRange(
      2,
      1,
      vendor.getLastRow() - 1,
      14
    ).getDisplayValues();

    for (let i = 0; i < rows.length; i++) {

      const d = rows[i];

      const vendorRow = i + 2;

      // Existing vendor automation converts
      // Place Order into Order Requested.

      const orderStatus = String(d[7] || '').trim().toLowerCase();
      if (!['order requested', 'order placed'].includes(orderStatus)) continue;


      try {

        if (!d[8] || !d[11]) {
          throw new Error('Missing Order Date or Request ID.');
        }

        const id = String(d[11]).trim();

        const linkedCase = props.getProperty(
          'NJTEST_LINK_' + id
        );

        let caseId = display[i][12].trim();

        let client = display[i][13]
          .trim().toUpperCase();

        // Recover legacy NewJaisa orders.

        if (!caseId && linkedCase) {

          caseId = linkedCase;

        }

        if (!client && linkedCase) {

          client = 'NJ';

        }

        if (
          !caseId ||
          !NJ_VENDOR_CLIENTS.includes(client)
        ) {

          throw new Error(
            'Missing Case ID or invalid client.'
          );

        }

        if (
          linkedCase &&
          (client !== 'NJ' ||
           linkedCase !== caseId)
        ) {

          throw new Error(
            'Order client or case linkage changed.'
          );

        }

        const part = String(d[0]).trim();
        const model = String(d[1]).trim();

        const q = Number(d[2]);

        const c = Number(d[3]);

        const warranty = String(d[4]).trim();

        if (
          !NJ_TEST_ALLOWED_PARTS.includes(part) ||
          !model ||
          !Number.isSafeInteger(q) ||
          q < 1 ||
          typeof d[3] !== 'number' ||
          !Number.isFinite(c) ||
          c <= 0 ||
          !warranty
        ) {

          throw new Error(
            'Invalid part, model, quantity, cost or warranty.'
          );

        }

        const pricing = njCalculatePricing_(
          client, part, q, c
        );

        const existing = ledger.getLastRow() > 1
          ? ledger.getRange(
              2,
              1,
              ledger.getLastRow() - 1,
              18
            ).getValues()
          : [];

        const hits = existing.map((v, j) =>
          String(v[0]) === id ? j + 2 : 0
        ).filter(Boolean);

        if (hits.length > 1) {

          throw new Error(
            'Duplicate internal order ID.'
          );

        }

        let ledgerRow = hits[0];

        // Validate existing order snapshot.

        if (ledgerRow) {

          const saved = ledger.getRange(
            ledgerRow, 1, 1, 18
          ).getValues()[0];

          if (
            String(saved[1]) !== caseId ||
            String(saved[3]) !== model ||
            saved[4] !== part ||
            saved[5] !== q ||
            saved[6] !== c ||
            String(saved[12]) !== warranty ||
            (saved[15] && saved[15] !== client)
          ) {

            throw new Error(
              'Order changed after ledger entry.'
            );

          }

          // Recover metadata on older orders.

          if (!saved[15] && linkedCase) {

            ledger.getRange(
              ledgerRow, 16, 1, 3
            ).setValues([[

              'NJ',
              'B2B',
              saved[14]
                ? 'MASTER UPDATED'
                : 'PENDING MASTER UPDATE'

            ]]);

          }

          if (
            saved[14] ||
            saved[17] === 'MASTER UPDATED' ||
            saved[17] === 'B2C COST SAVED' ||
            saved[17] === 'MARKUP RULES PENDING' ||
            saved[17] === 'B2B COST SAVED'
          ) {

            continue;

          }

          if (
            saved[7] !== pricing.markup ||
            saved[8] !== pricing.selling ||
            saved[10] !== pricing.totalSelling
          ) {

            throw new Error(
              'Pricing changed since ledger write.'
            );

          }

        }

        // Save procurement cost first,
        // regardless of the client type.

        if (!ledgerRow) {

          ledger.appendRow([

            id,
            safeTestVendorText_(caseId),
            d[8],
            safeTestVendorText_(model),
            part,
            q,
            c,
            pricing.markup,
            pricing.selling,
            pricing.totalCost,
            pricing.totalSelling,
            pricing.totalMarkup,
            safeTestVendorText_(warranty),
            safeTestVendorText_(d[5]),
            '',
            client,
            client === 'B2C' ? 'B2C' : 'B2B',
            client === 'NJ'
              ? 'PENDING MASTER UPDATE'
              : client === 'B2C'
                ? 'B2C COST SAVED'
                : pricing.status ===
                  'MARKUP RULES PENDING'
                    ? 'MARKUP RULES PENDING'
                    : 'B2B COST SAVED'

          ]);

          ledgerRow = ledger.getLastRow();

          SpreadsheetApp.flush();

        }

        // B2C, Bright and Edify must never
        // update the NewJaisa master sheet.

        if (client !== 'NJ') {

          Logger.log(
            client + ' order saved: ' + id
          );

          continue;

        }

        // NewJaisa requires a verified link.

// Allow manually entered NewJaisa orders
// after verifying the actual master case.

if (!linkedCase) {

  const masterRow = njFindCase_(
    source, caseId
  );

  const masterModel = source.getRange(
    masterRow,
    njHeaderColumn_(
      source,
      'Item Model/Description'
    )
  ).getDisplayValue().trim();

  if (masterModel !== model) {

    throw new Error(
      'Manual NJ order: model mismatch.'
    );

  }

  props.setProperty(
    'NJTEST_LINK_' + id,
    caseId
  );

} else if (linkedCase !== caseId) {

  throw new Error(
    'NewJaisa case linkage mismatch.'
  );

}

        njUpdateMasterPricing_(

          source,
          ledger,
          ledgerRow,
          existing,
          id,
          caseId,
          model,
          part,
          q,
          warranty,
          pricing

        );

        vendor.getRange(vendorRow, 12)
          .clearNote();

      } catch (err) {

        const message =
          'Vendor row ' + vendorRow +
          ': ' + err.message;

        errors.push(message);

        Logger.log(message);

        vendor.getRange(vendorRow, 12)
          .setNote(message);

      }

    }

    }
  } finally {

    lock.releaseLock();

  }
// Process queued approval emails after
// releasing the internal pricing lock.

retryPendingApprovalRequests();

  // Surface failures in Apps Script executions.

  if (errors.length) {

    throw new Error(
      errors.join('\n').slice(0, 3000)
    );

  }

}


// ==========================================
// NEWJAISA MASTER PRICING UPDATE
// ==========================================

function njUpdateMasterPricing_(
  source,
  ledger,
  ledgerRow,
  existing,
  id,
  caseId,
  model,
  part,
  q,
  warranty,
  pricing
) {

  const row = njFindCase_(source, caseId);

  const col = name =>
    njHeaderColumn_(source, name);

  const read = name =>
    source.getRange(row, col(name))
      .getDisplayValue().trim();

  if (read('Item Model/Description') !== model) {
    throw new Error('Master model mismatch.');
  }

  if (terminalState_(
    read('Status'),
    read('Case Status')
  )) {
    Logger.log('Case closed; order kept in ledger, master pricing not updated: ' + caseId);
    return;
  }

  // Cases typed into the master by hand are not part of the email automation.
  if (!ledgerActive_(caseId)) {
    Logger.log('Manual case; order kept in ledger, no approval email: ' + caseId);
    return;
  }

  if (
    !isAutomationArmed_() ||
    !rowAllowsEmailWork_(source, row)
  ) {
    throw new Error('Master case is not eligible.');
  }

  if (
    read('Approval Sent') ||
    read('Approval Received')
  ) {
    return;
  }

  const vendorRows = vendorRowsV4_(true);
  const requested = vendorRows.filter(v =>
    String(v[12]).trim() === caseId &&
    String(v[13]).trim().toUpperCase() === 'NJ'
  );

  if (!requested.length) {
    throw new Error('No vendor requests found.');
  }

  const ready = requested.every(v =>
    ['order requested', 'order placed']
      .includes(String(v[7]).trim().toLowerCase()) &&
    v[11] &&
    v[4] &&
    String(v[1]).trim() === model
  );

  if (!ready) {
    Logger.log('Waiting for all parts: ' + caseId);
    return;
  }

  const allOrders = ledger.getRange(
    2, 1, ledger.getLastRow() - 1, 18
  ).getValues();

  const orders = [];

  for (const request of requested) {

    const requestId = String(request[11]).trim();

    const hits = allOrders
      .map((v, i) => ({data: v, row: i + 2}))
      .filter(item =>
        String(item.data[0]) === requestId &&
        String(item.data[1]) === caseId &&
        item.data[15] === 'NJ'
      );

    if (hits.length !== 1) {
      Logger.log(
        'Waiting for valid internal order: ' +
        requestId
      );
      return;
    }

    const item = hits[0];
    const v = item.data;

    if (
      String(v[3]) !== model ||
      String(v[4]) !== request[0] ||
      typeof v[10] !== 'number' ||
      !Number.isFinite(v[10]) ||
      v[10] <= 0 ||
      !v[12]
    ) {
      throw new Error('Invalid internal order.');
    }

    if (orders.some(o => o.row === item.row)) {
      throw new Error('Duplicate vendor request ID.');
    }

    orders.push(item);
  }

  const total = orders.reduce(
    (sum, item) => sum + item.data[10],
    0
  );

  const formatDetail = v =>
    v[4] +
    ' — ' + v[5] +
    ' unit(s) — ₹' + v[8] +
    ' per unit — ' + v[12] +
    ' warranty';

  const details = orders
    .map(item => formatDetail(item.data))
    .join('\n');

  const costCol = col('Cost');
  const spareCol = col('Spare Part Details');

  const oldCost = source.getRange(
    row, costCol
  ).getValue();

  const oldDetail = read('Spare Part Details');

  // Allow recovery of previously saved
  // single-part automated pricing.

  if (oldCost !== '' || oldDetail !== '') {

    const previous = orders.filter(item =>
      oldDetail.split('\n')
        .includes(formatDetail(item.data))
    );

    const previousTotal = previous.reduce(
      (sum, item) => sum + item.data[10], 0
    );

    const previousDetails = previous
      .map(item => formatDetail(item.data))
      .join('\n');

    if (
      Math.abs(Number(oldCost) - previousTotal) > 0.001 ||
      previousDetails !== oldDetail
    ) {
      throw new Error(
        'Existing manual pricing requires review.'
      );
    }
  }

  if (spareCol !== costCol + 1) {
    throw new Error('Pricing columns not adjacent.');
  }

  source.getRange(row, costCol, 1, 2)
    .setValues([[
      Math.round(total * 100) / 100,
      details
    ]]);

  source.getRange(row, spareCol)
    .setWrap(true);

  // Queue the existing approval email.

  source.getRange(row, col('Approval Sent'))
    .setValue('SEND');

  SpreadsheetApp.flush();

  orders.forEach(item => {

    ledger.getRange(item.row, 15)
      .setValue(new Date());

    ledger.getRange(item.row, 18)
      .setValue('MASTER UPDATED');

  });

  SpreadsheetApp.flush();

  Logger.log(
    'Combined pricing saved: ' + caseId +
    ' | Parts: ' + orders.length +
    ' | Total: ' + total
  );
}


// ==========================================
// PRICING TEST - NO SHEET WRITES
// ==========================================

function testCommonClientPricing() {

  ['NJ', 'BIS', 'ED', 'B2C']
    .forEach(client => {

      const result = njCalculatePricing_(

        client,
        'Battery',
        2,
        400

      );

      Logger.log(

        client + ' | ' +
        JSON.stringify(result)

      );

    });

}