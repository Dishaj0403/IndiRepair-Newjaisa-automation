/**
 * CLAIM SHEET (NewJaisa) - lives in the MASTER SHEET project.
 *
 * Spare & MBD Charge = selling price (Internal_Orders) + Overhead Cost. Shown as ONE figure.
 * Call Charge        = CLAIM.VISIT_CHARGE when the case has an Onsite Call Type.
 * NJ Approved amount and Remarks are left blank and filled in by hand.
 *
 * Day 3 : internal check email, only if something needs fixing.
 * Day 5 : claim for the previous calendar month is prepared.
 * A failed run on day 5 is retried automatically every following day.
 *
 * Everything is matched by Case ID. It makes no difference whether an order or a
 * closing was done by the automation or by hand.
 *
 * Internal tabs (internal cost spreadsheet): Claim_Check, Claim_Register, and
 * Claim_Closings (closing dates of cases closed outside the automation).
 * Client claim sheet: ONE permanent spreadsheet for all months and years. Each
 * month's cases are added below the earlier ones and the SAME link is emailed.
 * It is separate from the internal spreadsheet, which must never be shared.
 *
 * Run once: setupClaimSheet()
 */
const CLAIM_CHECK_TAB = 'Claim_Check';
const CLAIM_REGISTER_TAB = 'Claim_Register';
const CLAIM_CLOSINGS_TAB = 'Claim_Closings';
const CLAIM_CLOSINGS_HEADERS = ['Case ID', 'Closed On'];
const CLAIM_OVERHEAD_HEADER = 'Overhead Cost';
const CLAIM_OVERHEAD_ALIASES = [
  'overhead cost', 'overhead', 'overhead charges', 'miscellaneous charges',
  'miscellaneous cost', 'misc charges', 'misc cost'
];
const CLAIM_REGISTER_HEADERS = [
  'Case ID', 'Claim Month', 'Part Cost', 'Visit Cost', 'Total', 'Prepared At'
];
const CLAIM_CHECK_HEADERS = [
  'Case ID', 'Status', 'Result', 'Reason / Note', 'Vendor CP', 'Internal CP',
  'Selling Price', 'Overhead Cost', 'Part Cost', 'Visit Cost', 'Total'
];
const CLAIM_CLIENT_HEADERS = [
  'Received', 'Scheduled Date', 'Ticket Number', 'Serial Number', 'Asset Type',
  'Item Model/Description', 'Suspected Issue', 'Onsite Assigned To',
  'Address with PIN Code', 'Customer Name', 'Customer Contact Number', 'Status',
  'Cost', 'Spare part details', 'Spare & MBD Charge', 'Call Charge',
  'Total amount', 'NJ Approved amount', 'Remarks'
];


// ==========================================
// CONFIG, DATES, STATE
// ==========================================

function claimConfig_() {
  const c = clientConfig_().CLAIM;
  if (!c) throw new Error('CLAIM block missing in ClientConfig.gs');
  const bad = [];
  if (!['DRAFT', 'AUTO'].includes(c.MODE)) bad.push('MODE must be DRAFT or AUTO');
  for (const k of ['TO', 'ALERT_TO']) {
    if (!Array.isArray(c[k]) || !c[k].length || c[k].some(x => !addr_(x))) {
      bad.push(k + ' must be a list of email addresses');
    }
  }
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(c.START_MONTH)) bad.push('START_MONTH must look like 2026-12');
  if (!(Number(c.VISIT_CHARGE) >= 0)) bad.push('VISIT_CHARGE must be a number');
  if (bad.length) throw new Error('Invalid CLAIM config: ' + bad.join('; '));
  return c;
}

function claimFormat_(date, pattern) {
  return Utilities.formatDate(date, WORKING_HOURS.TIME_ZONE, pattern);
}

// The month being claimed: always the calendar month before today (IST).
function claimMonth_() {
  const [y, m] = claimFormat_(new Date(), 'yyyy-MM').split('-').map(Number);
  return m === 1 ? (y - 1) + '-12' : y + '-' + String(m - 1).padStart(2, '0');
}

function claimMonthLabel_(month) {
  return claimFormat_(new Date(month + '-15T12:00:00Z'), 'MMMM yyyy');
}

function claimStateKey_(month) {
  return clientConfig_().PROPERTY_PREFIX + 'CLAIM_STATE_' + month;
}
function claimState_(month) {
  return JSON.parse(props_().getProperty(claimStateKey_(month)) || '{}');
}
function saveClaimState_(month, state) {
  props_().setProperty(claimStateKey_(month), JSON.stringify(state));
}


// ==========================================
// READ SHEETS
// ==========================================

function claimColumn_(headers, names, required) {
  const hits = headers.map((h, i) => names.includes(norm_(h)) ? i : -1).filter(i => i >= 0);
  if (hits.length > 1) throw new Error('Duplicate column: ' + names[0]);
  if (!hits.length && required) throw new Error('Missing column: ' + names[0]);
  return hits.length ? hits[0] : -1;
}

function claimInternalSheet_() {
  const sh = SpreadsheetApp.openById(NJ_COST_ID).getSheetByName('Internal_Orders');
  if (!sh || !sh.getLastRow()) throw new Error('Internal_Orders not found or empty.');
  return sh;
}

function claimTab_(name, headers) {
  const book = SpreadsheetApp.openById(NJ_COST_ID);
  const sh = book.getSheetByName(name) || book.insertSheet(name);
  if (!sh.getLastRow()) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
    // Text format: stops Sheets turning "2026-12" into a date.
    sh.getRange('A:B').setNumberFormat('@');
  }
  return sh;
}

// Works with both ledger layouts (6 columns and 18 columns): reads by header.
function claimLedger_() {
  const data = claimInternalSheet_().getDataRange().getValues();
  const h = data[0];
  const c = {
    client: claimColumn_(h, ['client'], true),
    caseId: claimColumn_(h, ['case id'], true),
    part: claimColumn_(h, ['spare part'], true),
    cp: claimColumn_(h, ['total cost price'], true),
    sp: claimColumn_(h, ['total selling price'], true),
    overhead: claimColumn_(h, CLAIM_OVERHEAD_ALIASES, true)
  };
  return data.slice(1).map((r, i) => ({
    row: i + 2,
    client: norm_(r[c.client]).toUpperCase(),
    caseId: ticket_(r[c.caseId]),
    part: String(r[c.part]).trim(),
    cp: r[c.cp],
    sp: r[c.sp],
    overhead: r[c.overhead]
  })).filter(r => r.caseId || r.part || r.overhead !== '');
}

function claimVendorOrders_() {
  return vendorRowsV4_(false).filter(d => norm_(d[13]) === 'nj' && ticket_(d[12])).map(d => ({
    ordered: ['order requested', 'order placed'].includes(norm_(d[7])),
    caseId: ticket_(d[12]),
    part: String(d[0]).trim(),
    quantity: Number(d[2]),
    warranty: String(d[4]).trim(),
    cp: claimRound_(Number(d[3]) * Number(d[2]))
  }));
}

function claimMasterCases_() {
  const sh = mainSheet_();
  validateLayout_(sh);
  if (sh.getLastRow() < 2) return [];
  const range = sh.getDataRange();
  const raw = range.getValues(), show = range.getDisplayValues();
  const col = clientConfig_().COL;
  const callType = claimColumn_(show[0], ['onsite call type', 'on site call type', 'on-site call type'], true);
  const scheduled = claimColumn_(show[0], ['onsite scheduled date', 'scheduled date', 'sheduled date'], true);
  // By header; otherwise the fixed position used by the email intake.
  const at = (name, position) => {
    const i = claimColumn_(show[0], [name], false);
    return i < 0 ? position - 1 : i;
  };
  const c = {
    serial: at('serial number', 5), asset: at('asset type', 6), issue: at('suspected issue', 8),
    assigned: at('onsite assigned to', 11), address: at('address with pin code', 12),
    customer: at('customer name', 13), contact: at('customer contact number', 15)
  };
  return show.slice(1).map((r, i) => ({
    received: r[0], serial: r[c.serial], asset: r[c.asset], model: r[col.MODEL - 1],
    issue: r[c.issue], assigned: r[c.assigned], address: r[c.address],
    customer: r[c.customer], contact: r[c.contact],
    caseId: ticket_(r[col.TICKET - 1]),
    intake: raw[i + 1][0],
    status: r[col.STATUS - 1],
    caseStatus: r[col.CASE - 1],
    approval: r[col.RECEIVED - 1],
    callType: r[callType],
    scheduled: r[scheduled],
    approvedCost: raw[i + 1][col.COST - 1],
    quantity: r[col.QUANTITY - 1]
  })).filter(c => c.caseId);
}

function claimClosings_() {
  const sh = ledgerSheet_(getSpreadsheet_(), false), out = Object.create(null);
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(r => {
    out[ticket_(r[0])] = {state: String(r[1]), at: r[2], reason: String(r[3])};
  });
  return out;
}

// Closing dates for cases the automation did not close itself. A case is dated to
// the previous daily scan, so one closed late on the 31st stays in that month.
function claimStampClosings_(cases, closings) {
  const sh = claimTab_(CLAIM_CLOSINGS_TAB, CLAIM_CLOSINGS_HEADERS), out = Object.create(null);
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues()
      .forEach(r => { out[ticket_(r[0])] = r[1].trim(); });
  }
  const key = clientConfig_().PROPERTY_PREFIX + 'CLAIM_LAST_SCAN';
  const previous = props_().getProperty(key), today = claimFormat_(new Date(), 'yyyy-MM-dd');
  // First scan ever: these were closed at some point since the automation was set up.
  const since = cutoverMs_() ? claimFormat_(new Date(cutoverMs_()), 'yyyy-MM') : '';
  const date = previous || (since >= claimConfig_().START_MONTH ? today : 'UNKNOWN');
  const fresh = [];
  cases.forEach(c => {
    const known = closings[c.caseId];
    if (out[c.caseId] || !claimOutcome_(c.status, c.caseStatus)) return;
    if (known && ['CLOSED', 'FAILED'].includes(known.state)) return;
    out[c.caseId] = date;
    fresh.push([c.caseId, date]);
  });
  if (fresh.length) {
    const first = sh.getLastRow() + 1;
    claimRoom_(sh, first + fresh.length - 1);
    sh.getRange(first, 1, fresh.length, 2).setNumberFormat('@').setValues(fresh);
    SpreadsheetApp.flush();
  }
  props_().setProperty(key, today);
  return out;
}

function claimRegister_() {
  const sh = claimTab_(CLAIM_REGISTER_TAB, CLAIM_REGISTER_HEADERS);
  if (sh.getLastRow() < 2) return [];
  const range = sh.getRange(2, 1, sh.getLastRow() - 1, 6);
  const show = range.getDisplayValues();
  return range.getValues().map((r, i) => [ticket_(show[i][0]), show[i][1].trim(), ...r.slice(2)])
    .filter(r => r[0]);
}


// ==========================================
// RULES
// ==========================================

function claimRound_(x) { return Math.round(x * 100) / 100; }

// Only Closed and Cancelled are claimed. Failed is reported, not claimed.
function claimOutcome_(status, caseStatus) {
  const both = [status, caseStatus];
  if (both.some(s => /^(case )?cancel(l?ed)?$/.test(normalizedEmailStatus_(s)))) return 'Cancelled';
  const states = both.map(normalizeCaseStatus_);
  if (states.includes('FAILED')) return 'Failed';
  return states.includes('CLOSED') || terminalState_(status, caseStatus) === 'CLOSED' ? 'Closed' : '';
}

// A status such as "Done" would otherwise leave a finished case unbilled, unnoticed.
function claimStatusUnclear_(status) {
  const s = normalizedEmailStatus_(status);
  return !!s && !activeEmailStatus_(status) && !normalizeCaseStatus_(status);
}

function claimHasVisit_(callType) {
  return !['', '-', 'na', 'n/a', 'no', 'none'].includes(norm_(callType));
}

// 'IN', 'LATER' (next claim), 'OLD' (before this system) or 'UNKNOWN'.
function claimPeriod_(item, closing, month, stamp) {
  const start = claimConfig_().START_MONTH;
  const valid = d => d instanceof Date && !isNaN(d.getTime());
  const monthOf = d => claimFormat_(d, 'yyyy-MM');
  const terminal = closing && ['CLOSED', 'FAILED'].includes(closing.state);
  if (terminal && /quarantined/i.test(closing.reason)) return 'OLD';
  if (terminal && valid(closing.at)) {
    const m = monthOf(closing.at);
    return m < start ? 'OLD' : m > month ? 'LATER' : 'IN';
  }
  if (/^\d{4}-\d{2}/.test(stamp || '')) {
    const m = stamp.slice(0, 7);
    return m < start ? 'OLD' : m > month ? 'LATER' : 'IN';
  }
  // No recorded closing date. Safe only if the case itself began after START_MONTH.
  if (valid(item.intake)) {
    const m = monthOf(item.intake);
    if (m > month) return 'LATER';
    if (m >= start) return 'IN';
  }
  return 'UNKNOWN';
}

// CP rule: every internal order must have a vendor order with the same part and cost.
function claimCpProblem_(internal, vendor) {
  const list = rows => rows.map(r => r.part + ' \u20b9' + claimRound_(Number(r.cp))).sort();
  const a = list(internal), b = list(vendor);
  return JSON.stringify(a) === JSON.stringify(b) ? '' :
    'CP mismatch. Vendor: ' + (b.join(', ') || 'no order') +
    ' | Internal: ' + (a.join(', ') || 'no order');
}

// Client-facing: part, quantity if above 1, warranty. Never a price.
function claimPartDetail_(o) {
  const w = o.warranty;
  return o.part + (o.quantity > 1 ? ' x' + o.quantity : '') +
    (w ? ' - ' + w + (/warranty/i.test(w) ? '' : ' warranty') : '');
}

function claimCase_(item, outcome, period, ledger, vendor) {
  const cfg = claimConfig_(), problems = [], notes = [];
  const mine = ledger.filter(r => r.caseId === item.caseId && (r.client === 'NJ' || !r.client));
  const requests = vendor.filter(r => r.caseId === item.caseId);
  const orders = requests.filter(r => r.ordered);
  const parts = mine.filter(r => r.part || r.cp !== '' || r.sp !== '');

  if (period === 'UNKNOWN') {
    problems.push('Closing date not recorded and case predates START_MONTH. ' +
      'Bill manually and add the Case ID to ' + CLAIM_REGISTER_TAB);
  }
  mine.filter(r => !r.client).forEach(r => problems.push('Client missing in Internal_Orders row ' + r.row));

  const cp = claimCpProblem_(parts, orders);
  if (cp) problems.push(cp);

  let selling = 0, overhead = 0;
  parts.forEach(r => {
    if (typeof r.sp !== 'number' || r.sp <= 0) problems.push('Selling price missing in Internal_Orders row ' + r.row);
    else selling += r.sp;
  });
  mine.forEach(r => {
    if (r.overhead === '') return;
    if (typeof r.overhead !== 'number' || r.overhead < 0) problems.push('Overhead is not a valid number in Internal_Orders row ' + r.row);
    else overhead += r.overhead;
  });

  if (/^(no|not approved|rejected)$/i.test(String(item.approval).trim()) && parts.length) {
    notes.push('Client replied NOT APPROVED but a part was ordered - confirm before sending');
  }
  const masterQty = Number(item.quantity);
  if (item.quantity && orders.some(o => o.quantity !== masterQty)) {
    notes.push('Master quantity ' + item.quantity + ' differs from ordered quantity (ordered quantity used)');
  }

  requests.filter(r => !r.ordered && r.cp > 0).forEach(r => notes.push(
    r.part + ' has a vendor price but no order, so it is not billed. If it was used, place the order'));
  if (typeof item.approvedCost === 'number' && parts.length && !problems.length &&
      Math.abs(item.approvedCost - selling) > 0.005) {
    notes.push('Master Cost is \u20b9' + item.approvedCost + ' but the ordered parts come to \u20b9' + claimRound_(selling));
  }

  const visit = claimHasVisit_(item.callType) ? Number(cfg.VISIT_CHARGE) : 0;
  const partCost = claimRound_(selling + overhead);
  const total = claimRound_(partCost + visit);
  const result = problems.length ? 'HOLD' : total === 0 ? 'NOTHING TO BILL' : 'OK';
  const sum = rows => claimRound_(rows.reduce((s, r) => s + (Number(r.cp) || 0), 0));
  return {
    caseId: item.caseId, outcome, result, note: problems.concat(notes).join(' | '),
    vendorCp: sum(orders), internalCp: sum(parts), selling: claimRound_(selling),
    overhead: claimRound_(overhead), partCost, visit, total,
    item, details: orders.map(claimPartDetail_).join(', ')
  };
}

function claimProblem_(caseId, note) {
  return {
    caseId, outcome: '', result: 'HOLD', note, vendorCp: '', internalCp: '', selling: '',
    overhead: '', partCost: '', visit: '', total: ''
  };
}

function claimEvaluate_(month) {
  const cases = claimMasterCases_(), ledger = claimLedger_(), vendor = claimVendorOrders_();
  const closings = claimClosings_(), stamps = claimStampClosings_(cases, closings), out = [], count = Object.create(null);
  cases.forEach(c => { count[c.caseId] = (count[c.caseId] || 0) + 1; });
  const registered = Object.create(null);
  const register = claimRegister_(), known = new Set(register.map(r => r[0]));
  register.filter(r => r[1] !== month).forEach(r => { registered[r[0]] = r; });
  const book = claimBook_(false), sheetRows = book ? claimClientRows_(claimClientTab_(book)) : {};
  const done = new Set();

  for (const item of cases) {
    if (done.has(item.caseId)) continue;
    const outcome = claimOutcome_(item.status, item.caseStatus);
    if (!outcome) {
      if (claimStatusUnclear_(item.status)) {
        done.add(item.caseId);
        out.push(claimProblem_(item.caseId, 'Status "' + item.status +
          '" is not recognised. Use Closed or Cancelled if the case is finished'));
      }
      continue;
    }
    done.add(item.caseId);
    const prior = registered[item.caseId];
    const period = prior ? 'IN' : claimPeriod_(item, closings[item.caseId], month, stamps[item.caseId]);
    if (['OLD', 'LATER'].includes(period)) continue;
    const line = claimCase_(item, outcome, period, ledger, vendor);

    if (prior) {
      // Never billed twice. Report it if costs were changed after it was claimed.
      if (typeof prior[4] === 'number' && Math.abs(prior[4] - line.total) > 0.005) {
        line.result = 'CHANGED AFTER CLAIM';
        line.note = 'Claimed ' + prior[1] + ' at \u20b9' + prior[4] + ', now \u20b9' + line.total +
          '. Not re-billed; settle manually.' + (line.note ? ' | ' + line.note : '');
        out.push(line);
      }
      continue;
    }
    if (count[item.caseId] > 1) {
      line.result = 'HOLD';
      line.note = 'Case ID appears ' + count[item.caseId] + ' times in master' + (line.note ? ' | ' + line.note : '');
    } else if (sheetRows[item.caseId] && !known.has(item.caseId)) {
      // Typed or pasted in by hand, e.g. claims from before this system.
      line.result = 'HOLD';
      line.note = 'Already in the claim sheet (row ' + sheetRows[item.caseId] + '), not added again' +
        (line.note ? ' | ' + line.note : '');
    } else if (outcome === 'Failed') {
      line.result = 'NOT CLAIMED';
      line.note = 'Case failed; only Closed/Cancelled are claimed' + (line.note ? ' | ' + line.note : '');
    }
    out.push(line);
  }

  // Case ID is the only link between the sheets, so a wrong one must never vanish silently.
  const lost = Object.create(null);
  const lose = (id, where) => { if (!count[id]) (lost[id || '(blank)'] = lost[id || '(blank)'] || new Set()).add(where); };
  vendor.filter(r => r.ordered).forEach(r => lose(r.caseId, 'a vendor order (' + r.part + ')'));
  ledger.filter(r => r.client === 'NJ' || (!r.client && r.overhead !== ''))
    .forEach(r => lose(r.caseId, 'Internal_Orders row ' + r.row));
  Object.keys(lost).forEach(id => out.push(claimProblem_(id,
    'Case ID is not in the master sheet. Found in ' + [...lost[id]].join(', '))));
  return out;
}


// ==========================================
// OUTPUT: INTERNAL TABS
// ==========================================

function claimWriteCheck_(lines) {
  const sh = claimTab_(CLAIM_CHECK_TAB, CLAIM_CHECK_HEADERS);
  const width = CLAIM_CHECK_HEADERS.length;
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, width).clearContent().setBackground(null);
  if (!lines.length) return;
  claimRoom_(sh, lines.length + 1);
  const range = sh.getRange(2, 1, lines.length, width);
  range.setValues(lines.map(l => [
    safeTestVendorText_(l.caseId), l.outcome, l.result, safeTestVendorText_(l.note),
    l.vendorCp, l.internalCp, l.selling, l.overhead, l.partCost, l.visit, l.total
  ]));
  range.setBackgrounds(lines.map(l => Array(width).fill(
    claimNeedsAttention_(l) ? '#f4cccc' : l.note ? '#fff2cc' : null)));
}

function claimNeedsAttention_(l) {
  return ['HOLD', 'CHANGED AFTER CLAIM'].includes(l.result);
}

function claimWriteRegister_(month, billed) {
  const sh = claimTab_(CLAIM_REGISTER_TAB, CLAIM_REGISTER_HEADERS);
  const old = sh.getLastRow() - 1, now = new Date();
  const rows = claimRegister_().filter(r => r[1] !== month)
    .concat(billed.map(l => [l.caseId, month, l.partCost, l.visit, l.total, now]));
  claimRoom_(sh, rows.length + 1);
  // Write first, trim after: a crash can never leave the register empty.
  if (rows.length) sh.getRange(2, 1, rows.length, 6).setValues(rows);
  if (old > rows.length) sh.getRange(rows.length + 2, 1, old - rows.length, 6).clearContent();
  SpreadsheetApp.flush();
}


// ==========================================
// OUTPUT: CLIENT FILE
// ==========================================

function claimBookKey_() { return clientConfig_().PROPERTY_PREFIX + 'CLAIM_BOOK_ID'; }

// The one permanent claim spreadsheet. Created once; never silently replaced,
// because NewJaisa keeps using the same link.
function claimBook_(create) {
  const id = props_().getProperty(claimBookKey_());
  if (id) {
    if (DriveApp.getFileById(id).isTrashed()) {
      throw new Error('The claim sheet is in the Drive bin. Restore it: ' + claimLink_(id));
    }
    return SpreadsheetApp.openById(id);
  }
  if (!create) return null;
  const book = SpreadsheetApp.create('IndiRepair Claim Sheet - NewJaisa');
  props_().setProperty(claimBookKey_(), book.getId());
  claimClientTab_(book);
  return book;
}

function claimLink_(id) { return 'https://docs.google.com/spreadsheets/d/' + id; }

function claimClientTab_(book) {
  const sh = book.getSheetByName('Claim') || book.getSheets()[0], width = CLAIM_CLIENT_HEADERS.length;
  if (!sh.getLastRow()) {
    sh.setName('Claim');
    sh.getRange(1, 1, 1, width).setValues([CLAIM_CLIENT_HEADERS])
      .setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff').setWrap(true);
    [130, 150, 90, 120, 90, 220, 170, 110, 300, 150, 120, 80, 80, 200, 100, 80, 90, 100, 180]
      .forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setFrozenRows(1);
  }
  const found = sh.getRange(1, 1, 1, width).getDisplayValues()[0];
  CLAIM_CLIENT_HEADERS.forEach((h, i) => {
    if (norm_(found[i]) !== norm_(h)) {
      throw new Error('Claim sheet column ' + (i + 1) + ' should be "' + h + '", found "' + found[i] + '"');
    }
  });
  return sh;
}

// Ticket number -> row in the claim sheet.
function claimClientRows_(sh) {
  const out = Object.create(null);
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 3, sh.getLastRow() - 1, 1).getDisplayValues().forEach((r, i) => {
    if (ticket_(r[0])) out[ticket_(r[0])] = i + 2;
  });
  return out;
}

// Columns A:Q only. NJ Approved amount and Remarks (R:S) are never written here.
function claimClientValues_(l) {
  const c = l.item, charge = l.partCost || '';
  // Cost equals the combined charge: a different figure would reveal the overhead.
  return [
    c.received, c.scheduled, l.caseId, c.serial, c.asset, c.model, c.issue,
    c.assigned, c.address, c.customer, c.contact, l.outcome
  ].map(safeTestVendorText_).concat([
    charge, safeTestVendorText_(l.details), charge, l.visit || '', l.total
  ]);
}

function claimRoom_(sh, lastRow) {
  if (lastRow > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), lastRow - sh.getMaxRows());
}

// Adds new cases at the bottom; earlier months are never touched. On a re-run,
// this month's cases are updated in place and `dropped` ones are removed.
function claimWriteClient_(sh, billed, dropped) {
  let rows = claimClientRows_(sh);
  dropped.map(id => rows[id]).filter(Boolean).sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  rows = claimClientRows_(sh);
  const put = (row, lines) => {
    sh.getRange(row, 1, lines.length, 12).setNumberFormat('@');
    sh.getRange(row, 1, lines.length, 17).setValues(lines.map(claimClientValues_))
      .setVerticalAlignment('top').setWrap(true);
  };
  billed.filter(l => rows[l.caseId]).forEach(l => put(rows[l.caseId], [l]));
  const fresh = billed.filter(l => !rows[l.caseId]);
  if (fresh.length) {
    const first = sh.getLastRow() + 1;
    claimRoom_(sh, first + fresh.length - 1);
    put(first, fresh);
  }
  SpreadsheetApp.flush();
}

function claimAlert_(subject, lines, intro) {
  const list = lines.map(l => '- Case ' + l.caseId + ' [' + l.result + ']: ' + l.note);
  GmailApp.sendEmail(claimConfig_().ALERT_TO.join(','), subject,
    intro + (list.length ? '\n\nNeeds attention:\n' + list.join('\n') : '') +
    '\n\nFull breakdown (internal only): https://docs.google.com/spreadsheets/d/' + NJ_COST_ID +
    ' > ' + CLAIM_CHECK_TAB);
}


// ==========================================
// CHECK AND PREPARE
// ==========================================

function runClaimCheck_(month, email) {
  const lines = claimEvaluate_(month);
  claimWriteCheck_(lines);
  const flagged = lines.filter(l => claimNeedsAttention_(l) || (l.result === 'OK' && l.note));
  if (email && flagged.length) {
    claimAlert_('[INTERNAL] Claim check ' + claimMonthLabel_(month) + ': ' + flagged.length + ' to review',
      flagged, 'The claim is prepared on the 5th. Cases on HOLD will be left out until fixed.');
  }
  njNotice_('Claim check', flagged.length ? 'REVIEW' : 'SUCCESS', '',
    lines.filter(l => l.result === 'OK').length + ' ready, ' + flagged.length + ' to review');
  return lines;
}

function claimMail_(label, count, link) {
  const body = 'Dear Team,\n\nThe claim sheet has been updated for ' + label + '. ' +
    count + (count === 1 ? ' case has' : ' cases have') + ' been added below the earlier claims.' +
    '\n\nClaim sheet: ' + link + '\n\nRegards,\n' + clientConfig_().SIGNATURE;
  return {
    subject: 'IndiRepair Claim Sheet - NewJaisa - ' + label, body,
    options: options_(escape_(body).replace(/\n/g, '<br>'))
  };
}

function prepareClaim_(month) {
  const cfg = claimConfig_(), me = addr_(Session.getEffectiveUser().getEmail());
  if (month < cfg.START_MONTH) throw new Error('Claims start from ' + cfg.START_MONTH + '; requested ' + month);
  const state = claimState_(month);
  if (['SENT', 'SENDING'].includes(state.status)) {
    throw new Error(month + ' claim already sent (or send attempted). Check Sent mail. Later cases go into the next claim.');
  }
  if (state.account && state.account !== me) {
    throw new Error('Run this from ' + state.account + ', which owns this claim draft.');
  }
  let oldDraft = null;
  if (state.draftId) {
    try { oldDraft = GmailApp.getDraft(state.draftId); } catch (e) { oldDraft = null; }
    if (!oldDraft) {
      throw new Error('The ' + month + ' draft is gone, so it was probably sent. ' +
        'If it was deleted unsent, run reopenClaimAfterDeletedDraft().');
    }
  }

  // Checked before anything is written: NewJaisa can see the claim sheet live.
  if (cfg.MODE === 'AUTO') assertOutboundEnabled_('claim email');

  const lines = runClaimCheck_(month, false);
  const billed = lines.filter(l => l.result === 'OK');
  const keep = new Set(billed.map(l => l.caseId));
  const dropped = claimRegister_().filter(r => r[1] === month && !keep.has(r[0])).map(r => r[0]);
  const flagged = lines.filter(l => claimNeedsAttention_(l) || (l.result === 'OK' && l.note));
  const label = claimMonthLabel_(month);

  if (!billed.length) {
    if (oldDraft) oldDraft.deleteDraft();
    if (dropped.length) claimWriteClient_(claimClientTab_(claimBook_(true)), [], dropped);
    claimWriteRegister_(month, []);
    saveClaimState_(month, {status: 'EMPTY', account: me});
    claimAlert_('[INTERNAL] No NewJaisa claim for ' + label, flagged, 'No case is ready to be claimed.');
    return;
  }

  const book = claimBook_(true), link = claimLink_(book.getId());
  const next = {status: 'BUILDING', draftId: state.draftId, account: me};
  saveClaimState_(month, next);
  // Register first, so a run that stops half-way can be repeated safely.
  // Dropped cases leave the sheet before they leave the register.
  const client = claimClientTab_(book);
  if (dropped.length) claimWriteClient_(client, [], dropped);
  claimWriteRegister_(month, billed);
  claimWriteClient_(client, billed, []);
  const total = claimRound_(billed.reduce((sum, l) => sum + l.total, 0));

  const to = clientConfig_().MODE === 'TEST' ? [clientConfig_().TEST_RECIPIENT] : cfg.TO;
  const {subject, body, options} = claimMail_(label, billed.length, link);

  if (cfg.MODE === 'AUTO') {
    // View access for the TO addresses only, so the link opens for them.
    book.addViewers(to);
    // Recorded BEFORE sending: an uncertain send is never repeated automatically.
    next.status = 'SENDING';
    saveClaimState_(month, next);
    GmailApp.sendEmail(to.join(','), subject, body, options);
    next.status = 'SENT';
  } else {
    next.draftId = GmailApp.createDraft(to.join(','), subject, body, options).getId();
    next.status = 'DRAFT';
  }
  saveClaimState_(month, next);
  if (oldDraft) oldDraft.deleteDraft();

  claimAlert_('[INTERNAL] NewJaisa claim ' + label + (next.status === 'SENT' ? ' SENT' : ' ready - review the Gmail draft'),
    flagged, billed.length + ' cases, total \u20b9' + total.toFixed(2) +
    '. Claim sheet: ' + link +
    (next.status === 'DRAFT' ? '\nShare the claim sheet with NewJaisa before sending the draft.' : ''));
  njNotice_('Claim', 'SUCCESS', '', label + ' ' + next.status + ': ' + billed.length + ' cases, total ' + total);
}


// ==========================================
// SCHEDULE
// ==========================================

// Runs daily: notes manual closings, checks on day 3, prepares from day 5 (once per month).
function claimDailyTick() {
  const day = Number(claimFormat_(new Date(), 'd')), month = claimMonth_();
  const status = claimState_(month).status;
  const prepare = month >= claimConfig_().START_MONTH && day >= 5 && (!status || status === 'BUILDING');
  const work = prepare ? () => prepareClaim_(month)
    : day === 3 && month >= claimConfig_().START_MONTH ? () => runClaimCheck_(month, true)
    : () => claimStampClosings_(claimMasterCases_(), claimClosings_()); // other days: note new closings

  // Other automations share this lock every minute, so wait for a turn.
  for (let i = 0; i < 6; i++) {
    let ran = false;
    try {
      njRunLocked_('claimDailyTick', () => {
        ran = true;
        work();
      });
    } catch (e) {
      claimAlert_('[INTERNAL] NewJaisa claim automation FAILED (' + claimMonthLabel_(month) + ')', [], error_(e));
      throw e;
    }
    if (ran) return;
  }
  throw new Error('Claim deferred: automation busy. It retries tomorrow.');
}

function claimFromMenu_(name, fn) {
  let ran = false;
  njRunLocked_(name, () => { ran = true; fn(); });
  if (!ran) throw new Error('Automation busy. Try again in a minute.');
}
function checkClaimNow() {
  claimFromMenu_('checkClaimNow', () => { runClaimCheck_(claimMonth_(), false); });
}
function prepareClaimNow() {
  claimFromMenu_('prepareClaimNow', () => { prepareClaim_(claimMonth_()); });
}
// Test helper: checks the CURRENT month. Writes only Claim_Check; no email, no billing.
function testClaimCheckThisMonth() {
  claimFromMenu_('testClaimCheckThisMonth', () => { runClaimCheck_(claimFormat_(new Date(), 'yyyy-MM'), false); });
}
// Only if the monthly draft was deleted WITHOUT being sent.
function reopenClaimAfterDeletedDraft() {
  claimFromMenu_('reopenClaimAfterDeletedDraft', () => {
    const month = claimMonth_(), s = claimState_(month);
    if (s.status !== 'DRAFT') throw new Error('No draft claim to reopen for ' + month);
    saveClaimState_(month, {status: 'BUILDING', account: s.account});
    prepareClaim_(month);
  });
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Claim Sheet')
    .addItem('Check last month (internal)', 'checkClaimNow')
    .addItem('Prepare last month\'s claim', 'prepareClaimNow')
    .addToUi();
}

function setupClaimSheet() {
  claimConfig_();
  const sh = claimInternalSheet_();
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0];
  let col = claimColumn_(headers, CLAIM_OVERHEAD_ALIASES, false) + 1;
  if (!col) {
    // Added at the end, so the existing ledger columns do not move.
    col = headers.length + 1;
    if (sh.getMaxColumns() < col) sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
    sh.getRange(1, col).setValue(CLAIM_OVERHEAD_HEADER).setFontWeight('bold');
  }
  sh.getRange(2, col, sh.getMaxRows() - 1, 1).setNumberFormat('\u20b9#,##0.00');
  claimTab_(CLAIM_CHECK_TAB, CLAIM_CHECK_HEADERS);
  claimTab_(CLAIM_REGISTER_TAB, CLAIM_REGISTER_HEADERS);
  claimMasterCases_(); // validates master headers now, not on the 5th
  claimLedger_();
  const book = claimBook_(true);
  claimClientTab_(book);

  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'claimDailyTick')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('claimDailyTick').timeBased().everyDays(1).atHour(9)
    .inTimezone(WORKING_HOURS.TIME_ZONE).create();
  Logger.log('Claim sheet ready. Overhead column: ' + col + '. Mode: ' + claimConfig_().MODE);
  Logger.log('PERMANENT CLAIM SHEET LINK: ' + claimLink_(book.getId()));
}

// Creates a separate sample file for the CURRENT month. The real claim sheet is not touched.
// No email, and nothing is recorded as billed. Open the link in the execution log.
function previewClaimSheetThisMonth() { claimPreview_('previewClaimSheetThisMonth', false); }

// Same, and emails the sample to ALERT_TO only, to test the monthly email.
function testClaimEmailToMe() { claimPreview_('testClaimEmailToMe', true); }

function claimPreview_(name, email) {
  claimFromMenu_(name, () => {
    if (email) assertOutboundEnabled_('claim test email');
    const month = claimFormat_(new Date(), 'yyyy-MM');
    const lines = runClaimCheck_(month, false);
    const billed = lines.filter(l => l.result === 'OK');
    if (!billed.length) {
      throw new Error('No case is ready to claim this month (' + lines.length +
        ' closed/cancelled cases checked). See the reasons in ' + CLAIM_CHECK_TAB +
        ' in the internal cost sheet.');
    }
    const book = SpreadsheetApp.create('PREVIEW - IndiRepair Claim - NewJaisa - ' + claimMonthLabel_(month));
    claimWriteClient_(claimClientTab_(book), billed, []);
    Logger.log('PREVIEW claim sheet (' + billed.length + ' cases): ' + claimLink_(book.getId()));
    if (email) {
      const to = claimConfig_().ALERT_TO.join(',');
      const mail = claimMail_(claimMonthLabel_(month), billed.length, claimLink_(book.getId()));
      GmailApp.sendEmail(to, '[TEST] ' + mail.subject, mail.body, mail.options);
      Logger.log('Test email sent to ' + to);
    }
  });
}
