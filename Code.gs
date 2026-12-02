/**
 * Rent Roll & Arrears web app (container-bound script).
 * Open the Google Sheet > Extensions > Apps Script, paste this as Code.gs.
 */
const SHEET_NAME = 'Rent Roll';
const FIRST_ROW = 8; // first unit row in the sheet

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Rent Roll & Arrears')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function sheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Sheet "' + SHEET_NAME + '" not found.');
  return sh;
}

function iso_(v, tz) {
  return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : '';
}

/** Returns every unit plus the report date. Dates are sent as yyyy-MM-dd text. */
function getData() {
  const sh = sheet_();
  const tz = sh.getParent().getSpreadsheetTimeZone();
  const last = sh.getLastRow();
  const rows = last >= FIRST_ROW
    ? sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, 9).getValues()
    : [];
  const units = [];
  for (const r of rows) {
    if (!r[0] && !r[1]) continue; // skip fully blank rows
    units.push({
      unit: String(r[0] || '(no unit)'),
      tenant: String(r[1] || ''),
      rent: Number(r[2]) || 0,
      due: iso_(r[3], tz),
      paid: Number(r[4]) || 0,
      paidOn: iso_(r[5], tz),
      balance: Number(r[6]) || 0,
      days: Number(r[7]) || 0,
      status: String(r[8] || '')
    });
  }
  return { reportDate: iso_(sh.getRange('B2').getValue(), tz), units: units };
}

/** Adds a payment to a unit, stamps the date, and returns fresh data. */
function recordPayment(unit, amount, dateStr) {
  amount = Number(amount);
  if (!unit || !(amount > 0)) throw new Error('Choose a unit and enter an amount above 0.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const n = sh.getLastRow() - FIRST_ROW + 1;
    const ids = sh.getRange(FIRST_ROW, 1, n, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) !== unit) continue;
      const row = FIRST_ROW + i;
      if (!sh.getRange(row, 2).getValue()) throw new Error('Unit ' + unit + ' has no tenant.');
      const paid = Number(sh.getRange(row, 5).getValue()) || 0;
      sh.getRange(row, 5).setValue(paid + amount);
      sh.getRange(row, 6).setValue(dateStr ? new Date(dateStr + 'T12:00:00') : new Date());
      SpreadsheetApp.flush();
      return getData();
    }
    throw new Error('Unit ' + unit + ' was not found.');
  } finally {
    lock.releaseLock();
  }
}

/** Row just below the last unit or tenant in the table. */
function nextRow_(sh) {
  const last = sh.getLastRow();
  if (last < FIRST_ROW) return FIRST_ROW;
  const v = sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, 2).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] || v[i][1]) return FIRST_ROW + i + 1;
  return FIRST_ROW;
}

/** Block name = the letters at the start of a unit code (A101 -> A). */
function blockOf_(unit) {
  return String(unit).replace(/\d.*$/, '').toUpperCase();
}

/**
 * Adds vacant units to a block. A new block name creates the block;
 * an existing name adds more units to it. Units are numbered from 101.
 */
function addBlock(block, count) {
  block = String(block || '').trim().toUpperCase();
  count = Math.floor(Number(count));
  if (!/^[A-Z]{1,6}$/.test(block)) throw new Error('Block name must be 1 to 6 letters, for example D or EAST.');
  if (!(count >= 1 && count <= 50)) throw new Error('Enter between 1 and 50 units.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const start = nextRow_(sh);
    let maxNo = 100;
    if (start > FIRST_ROW) {
      sh.getRange(FIRST_ROW, 1, start - FIRST_ROW, 1).getValues().forEach(function (r) {
        if (blockOf_(r[0]) === block) {
          maxNo = Math.max(maxNo, parseInt(String(r[0]).replace(/^\D+/, ''), 10) || 0);
        }
      });
    }
    const ids = [], fx = [];
    for (let i = 0; i < count; i++) {
      const r = start + i;
      ids.push([block + (maxNo + 1 + i)]);
      fx.push([
        '=IF(B' + r + '="","",C' + r + '-E' + r + ')',
        '=IF(OR(B' + r + '="",G' + r + '<=0),0,MAX(0,$B$2-D' + r + '))',
        '=IF(B' + r + '="","Vacant",IF(G' + r + '<=0,"Paid",IF($B$2>D' + r + ',"Overdue",IF(E' + r + '>0,"Partial","Pending"))))'
      ]);
    }
    sh.getRange(start, 1, count, 1).setValues(ids);
    sh.getRange(start, 7, count, 3).setFormulas(fx);
    sh.getRange(start, 1, count, 9).setBorder(true, true, true, true, false, true, '#e0e3e0', SpreadsheetApp.BorderStyle.SOLID);
    sh.setRowHeights(start, count, 28);
    SpreadsheetApp.flush();
    return getData();
  } finally {
    lock.releaseLock();
  }
}

/** Moves a new tenant into a vacant unit. */
function addTenant(unit, name, rent, dueStr) {
  name = String(name || '').trim();
  rent = Number(rent);
  if (!unit) throw new Error('Choose a vacant unit.');
  if (!name) throw new Error('Enter the tenant name.');
  if (!(rent > 0)) throw new Error('Enter a monthly rent above 0.');
  if (!dueStr) throw new Error('Choose the rent due date.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    const end = nextRow_(sh);
    const ids = sh.getRange(FIRST_ROW, 1, end - FIRST_ROW, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) !== unit) continue;
      const row = FIRST_ROW + i;
      if (sh.getRange(row, 2).getValue()) throw new Error('Unit ' + unit + ' already has a tenant.');
      // B tenant, C rent due, D due date, E amount paid, F date paid
      sh.getRange(row, 2, 1, 5).setValues([[name, rent, new Date(dueStr + 'T12:00:00'), 0, '']]);
      SpreadsheetApp.flush();
      return getData();
    }
    throw new Error('Unit ' + unit + ' was not found.');
  } finally {
    lock.releaseLock();
  }
}
