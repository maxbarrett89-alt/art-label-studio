/**
 * Art Catalog – Google Sheet script
 * ----------------------------------
 * Paste this into your sheet: Extensions → Apps Script, replace everything, Save.
 *
 * What it does
 *  1. Gives every piece a permanent inventory number (ART-0001, ART-0002, …)
 *     the moment it gets a title. Numbers never change and are never reused,
 *     so you can sort and delete rows freely.
 *  2. Lets the Art Label & Barcode Studio app add pieces to this sheet and
 *     load the catalog straight from it (after you deploy it as a Web app).
 *
 * One-time setup
 *  - Pick "setupNumbers" in the dropdown at the top and click Run. Allow access.
 *  - Deploy → New deployment → gear icon → Web app
 *      Execute as: Me    Who has access: Anyone    → Deploy
 *  - Copy the Web app URL (ends in /exec) into the app's "Add a piece" tab.
 *  - If you change this code later: Deploy → Manage deployments → pencil →
 *    Version: New version → Deploy (the URL stays the same).
 */

const SHEET_NAME = 'Catalog';
const PREFIX = 'ART-';
const H_SKU = 'SKU';
const H_ITEM = 'Item #';
const H_TITLE = 'Title / description';
const DATE_COLS = ['Date acquired', 'Sold date'];
const MONEY_COLS = ['Cost', 'Asking price', 'Sold price'];

/* ---------- numbering when you type in the sheet ---------- */

function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== SHEET_NAME) return;
  const first = Math.max(2, e.range.getRow());
  const last = e.range.getLastRow();
  if (last < 2) return;
  stampRows_(sh, first, last);
}

// Run this once by hand after pasting the script.
function setupNumbers() {
  const sh = sheet_();
  clearOldFormula_(sh);
  const last = sh.getLastRow();
  if (last >= 2) stampRows_(sh, 2, last);
}

function stampRows_(sh, first, last) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(10000);
  try {
    const c = cols_(sh);
    if (!c.idx[H_SKU] || !c.idx[H_ITEM] || !c.idx[H_TITLE]) return;
    const width = Math.max(c.idx[H_SKU], c.idx[H_ITEM], c.idx[H_TITLE]);
    const n = last - first + 1;
    const rows = sh.getRange(first, 1, n, width).getValues();
    let next = nextNumber_(sh, c);
    let changed = false;
    rows.forEach(r => {
      const title = String(r[c.idx[H_TITLE] - 1]).trim();
      if (!title) return;
      if (!r[c.idx[H_ITEM] - 1]) { r[c.idx[H_ITEM] - 1] = next++; changed = true; }
      const sku = skuFor_(r[c.idx[H_ITEM] - 1]);
      if (r[c.idx[H_SKU] - 1] !== sku) { r[c.idx[H_SKU] - 1] = sku; changed = true; }
    });
    if (changed) {
      sh.getRange(first, c.idx[H_SKU], n, 1).setValues(rows.map(r => [r[c.idx[H_SKU] - 1]]));
      sh.getRange(first, c.idx[H_ITEM], n, 1).setValues(rows.map(r => [r[c.idx[H_ITEM] - 1]]));
      saveLast_(next - 1);
    }
  } finally {
    lock.releaseLock();
  }
}

/* ---------- web app: used by the label app ---------- */

// GET: send the whole catalog plus the dropdown choices for each column.
function doGet() {
  try {
    const sh = sheet_();
    clearOldFormula_(sh);
    const c = cols_(sh);
    const last = sh.getLastRow();
    let rows = [];
    if (last >= 2) {
      rows = sh.getRange(2, 1, last - 1, c.headers.length).getDisplayValues()
        .filter(r => r.some(v => String(v).trim() !== ''));
    }
    return json_({ ok: true, headers: c.headers, rows: rows, options: options_(sh, c.headers), sheetUrl: SpreadsheetApp.getActive().getUrl() });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

// POST: add one piece. Body: {"action":"add","piece":{"Title / description":"…", "Type":"…", …}}
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action !== 'add') throw new Error('Unknown action.');
    return json_(addPiece_(body.piece || {}));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function addPiece_(piece) {
  const title = String(piece[H_TITLE] || '').trim();
  if (!title) throw new Error('A title or short description is required.');
  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    clearOldFormula_(sh);
    const c = cols_(sh);
    if (!c.idx[H_SKU] || !c.idx[H_ITEM]) throw new Error('The Catalog tab needs "SKU" and "Item #" columns.');
    const num = nextNumber_(sh, c);
    const sku = skuFor_(num);
    const row = c.headers.map(() => '');
    Object.keys(piece).forEach(h => {
      if (!c.idx[h] || h === H_SKU || h === H_ITEM) return;
      row[c.idx[h] - 1] = cellValue_(h, piece[h]);
    });
    row[c.idx[H_SKU] - 1] = sku;
    row[c.idx[H_ITEM] - 1] = num;
    if (c.idx['Date acquired'] && row[c.idx['Date acquired'] - 1] === '') {
      row[c.idx['Date acquired'] - 1] = new Date();
    }
    const target = nextEmptyRow_(sh, c);
    sh.getRange(target, 1, 1, row.length).setValues([row]);
    saveLast_(num);
    SpreadsheetApp.flush();
    return { ok: true, sku: sku, item: num, row: target };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- helpers ---------- */

function sheet_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('No tab named "' + SHEET_NAME + '" in this spreadsheet.');
  return sh;
}

function cols_(sh) {
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0].map(s => String(s).trim());
  const idx = {};
  headers.forEach((h, i) => { if (h && !idx[h]) idx[h] = i + 1; });
  return { headers: headers, idx: idx };
}

// Removes the old SKU formula (type/medium codes) so numbers can be stamped in.
function clearOldFormula_(sh) {
  const c = cols_(sh);
  if (!c.idx[H_SKU]) return;
  const cell = sh.getRange(2, c.idx[H_SKU]);
  if (cell.getFormula()) cell.clearContent();
}

function skuFor_(num) {
  return PREFIX + String(num).padStart(4, '0');
}

function nextNumber_(sh, c) {
  const saved = Number(PropertiesService.getDocumentProperties().getProperty('lastNumber') || 0);
  const last = sh.getLastRow();
  let maxInSheet = 0;
  if (last >= 2 && c.idx[H_ITEM]) {
    sh.getRange(2, c.idx[H_ITEM], last - 1, 1).getValues()
      .forEach(([v]) => { const n = Number(v); if (n > maxInSheet) maxInSheet = n; });
  }
  return Math.max(saved, maxInSheet) + 1;
}

function saveLast_(n) {
  const p = PropertiesService.getDocumentProperties();
  const cur = Number(p.getProperty('lastNumber') || 0);
  if (n > cur) p.setProperty('lastNumber', String(n));
}

function nextEmptyRow_(sh, c) {
  const last = sh.getLastRow();
  if (last < 2) return 2;
  const vals = sh.getRange(2, 1, last - 1, c.headers.length).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (vals[i].some(v => v !== '' && v !== null && v !== false)) return i + 3;
  }
  return 2;
}

function cellValue_(h, v) {
  v = String(v == null ? '' : v).trim();
  if (!v) return '';
  if (DATE_COLS.indexOf(h) >= 0 && /^\d{4}-\d{2}-\d{2}$/.test(v)) {
    const p = v.split('-').map(Number);
    return new Date(p[0], p[1] - 1, p[2]);
  }
  if (MONEY_COLS.indexOf(h) >= 0) {
    const n = parseFloat(v.replace(/[^0-9.]/g, ''));
    if (!isNaN(n)) return n;
  }
  if (/^[=+\-@]/.test(v)) return "'" + v; // keep typed text from running as a formula
  return v;
}

// Dropdown choices, read from the sheet's own data validation rules.
function options_(sh, headers) {
  const out = {};
  const last = Math.min(Math.max(sh.getLastRow(), 3), 3);
  for (let r = 2; r <= last; r++) {
    const dvs = sh.getRange(r, 1, 1, headers.length).getDataValidations()[0];
    dvs.forEach((dv, i) => {
      const h = headers[i];
      if (!h || out[h] || !dv) return;
      const type = dv.getCriteriaType();
      const vals = dv.getCriteriaValues();
      let list = null;
      if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) list = vals[0];
      else if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) list = [].concat.apply([], vals[0].getDisplayValues());
      if (list) {
        list = list.map(s => String(s).trim()).filter(Boolean);
        if (list.length) out[h] = list.filter((s, k) => list.indexOf(s) === k);
      }
    });
  }
  return out;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
