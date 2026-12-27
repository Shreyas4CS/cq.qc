/**
 * COGNOQUEST KIT QC  -  Google Apps Script backend  (file name: Code.gs)
 * Paste this in your Google Sheet: Extensions > Apps Script.
 * The webpage (index.html) is hosted on Vercel and calls this script's /exec link.
 * After every change: Deploy > Manage deployments > pencil > New version > Deploy.
 * Deployment settings: Execute as "Me", Who has access "Anyone".
 * The link is public, so set PIN below in the Apps Script editor. Do not put the real PIN in GitHub.
 */

// Optional: put a PIN here, e.g. '4821', and the page will ask for it once per phone/laptop.
const PIN = '';

// Optional: a second PIN, needed only to change kit items or the box number.
const ADMIN_PIN = '';

// Used only the first time, to fill the "Kit Parts" tab. After that, edit items in the Admin page.
const FIRST_PARTS = [
  ['ESP32', 2],
  ['Battery', 6],
  ['Motor', 4],
  ['Motor driver', 1],
  ['Buzzer', 1]
];

const FONT = 'Lexend';           // font for every tab in the sheet
const ID_PREFIX = 'CQ';          // barcodes look like CQ001, CQ002 ...
const TAB = { boxes: 'Boxes', log: 'QC Log', checks: 'Part Checks', parts: 'Kit Parts' };
const HEAD = {
  boxes:  ['Box ID', 'Box name', 'Created', 'QC status', 'Parts OK', 'Parts total', 'Missing / failed', 'Checked by', 'QC time', 'Remarks', 'App data (do not edit)'],
  log:    ['QC time', 'Box ID', 'Box name', 'Result', 'Parts OK', 'Parts total', 'Missing / failed', 'Checked by', 'Remarks'],
  checks: ['QC time', 'Box ID', 'Box name', 'Component', 'Needed', 'OK', 'Not OK', 'Checked by'],
  parts:  ['Component', 'Quantity in one kit']
};
const STATUS = { wait: 'WAITING', done: 'QC DONE', not: 'NOT DONE' };
const COLOR  = { wait: '#fff3cd', done: '#c9f0dc', not: '#fbd5d3' };

/** Opening the /exec link in a browser only shows that the script is running. */
function doGet() {
  return ContentService.createTextOutput('CognoQuest Kit QC backend is running.');
}

/** The Vercel page sends every request here as JSON text: { action, data, pin }. */
function doPost(e) {
  let out;
  try {
    const b = JSON.parse(e.postData.contents);
    out = api(String(b.action || ''), JSON.stringify(b.data || {}), b.pin);
  } catch (err) {
    out = JSON.stringify({ ok: false, error: 'Bad request' });
  }
  return ContentService.createTextOutput(out).setMimeType(ContentService.MimeType.JSON);
}

/** Adds the "Kit QC" menu to the Google Sheet, next to Help. Reload the Sheet to see it. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Kit QC').addItem('Create sheet tabs', 'createTabs').addToUi();
}

/** The menu button: creates any missing tabs and says when it is done. */
function createTabs() {
  setup();
  SpreadsheetApp.getUi().alert('Ready. The tabs are: ' + Object.keys(TAB).map(function (k) { return TAB[k]; }).join(', '));
}

/** Run this once from the editor: it asks for permission and creates the tabs. */
function setup() {
  Object.keys(TAB).forEach(function (key) {
    const sh = getTab_(key);
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setFontFamily(FONT);
  });
  PropertiesService.getScriptProperties().setProperty('font', FONT);
}

/** Every request from the webpage goes through this function. Always returns JSON text. */
function api(action, json, pin) {
  try {
    if (PIN && String(pin || '') !== String(PIN)) return JSON.stringify({ ok: false, needPin: true, error: 'Wrong PIN' });
    const p = JSON.parse(json || '{}');
    if ((action === 'saveParts' || action === 'setNext') && ADMIN_PIN && String(p.adminPin || '') !== String(ADMIN_PIN)) return JSON.stringify({ ok: false, needAdmin: true, error: 'Wrong admin PIN' });
    const actions = { load: load_, get: get_, create: create_, saveQc: saveQc_, saveParts: saveParts_, setNext: setNext_ };
    if (!Object.prototype.hasOwnProperty.call(actions, action)) throw new Error('Unknown action');
    if (action === 'get') return JSON.stringify({ ok: true, data: get_(p) });
    // one save at a time, so two phones never get the same box number
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const data = actions[action](p);
      SpreadsheetApp.flush();
      return JSON.stringify({ ok: true, data: data });
    } finally { lock.releaseLock(); }
  } catch (e) {
    return JSON.stringify({ ok: false, error: String(e && e.message || e) });
  }
}

// ---------- actions ----------
function load_() {
  if (PropertiesService.getScriptProperties().getProperty('font') !== FONT) setup();   // fixes the font of older tabs once
  const boxes = readBoxes_();
  return { parts: readParts_(), boxes: boxes, next: lastNo_(boxes) + 1 };
}

/** Highest box number used so far, also counting boxes whose rows were deleted. */
function lastNo_(boxes) {
  return boxes.reduce(function (m, b) { return Math.max(m, Number(b.id.replace(/\D/g, '')) || 0); },
    Number(PropertiesService.getScriptProperties().getProperty('lastNo')) || 0);
}

/** Sets the number of the next box. Going back to a used number moves the old boxes to a backup tab. */
function setNext_(p) {
  const next = Math.floor(Number(p.next));
  if (!(next >= 1 && next <= 99999)) throw new Error('Enter a number from 1 to 99999');
  const used = readBoxes_().reduce(function (m, b) { return Math.max(m, Number(b.id.replace(/\D/g, '')) || 0); }, 0);
  if (next <= used) {
    if (!p.archive) throw new Error('Box numbers up to ' + used + ' are in use. Press Refresh in Boxes and try again.');
    const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
    getTab_('boxes').setName('Boxes until ' + Utilities.formatDate(new Date(), tz, 'dd MMM yyyy HH.mm.ss'));
    SpreadsheetApp.flush();
  }
  PropertiesService.getScriptProperties().setProperty('lastNo', String(next - 1));
  return load_();
}

function get_(p) {
  const id = cleanId_(p.id);
  const box = readBoxes_().filter(function (b) { return b.id === id; })[0];
  if (!box) throw new Error('Barcode ' + id + ' is not in the sheet');
  if (!box.items.length) box.items = freshItems_();
  return box;
}

function create_(p) {
  const name = text_(p.name, 24) || 'CognoQuest Box';
  const count = Math.floor(Number(p.count));
  if (!(count >= 1 && count <= 100)) throw new Error('Make 1 to 100 boxes at a time');
  const sh = getTab_('boxes');
  const props = PropertiesService.getScriptProperties();
  const last = lastNo_(readBoxes_());                      // a number is reused only after a reset
  const total = readParts_().reduce(function (n, x) { return n + x.qty; }, 0);
  const now = new Date(), rows = [], made = [];
  for (let i = 1; i <= count; i++) {
    const no = last + i, id = ID_PREFIX + ('000' + no).slice(-Math.max(3, String(no).length));
    rows.push([id, name + ' ' + no, now, STATUS.wait, 0, total, '', '', '', '', '']);
    made.push(id);
  }
  const at = append_('boxes', rows);
  sh.getRange(at, 4, rows.length, 1).setBackground(COLOR.wait);
  props.setProperty('lastNo', String(last + count));
  return readBoxes_().filter(function (b) { return made.indexOf(b.id) >= 0; });
}

function saveQc_(p) {
  const id = cleanId_(p.id), sh = getTab_('boxes');
  const box = readBoxes_().filter(function (b) { return b.id === id; })[0];
  if (!box) throw new Error('Barcode ' + id + ' is not in the sheet');
  const by = text_(p.by, 40), remarks = text_(p.remarks, 300);
  if (!by) throw new Error('Enter the name of the person checking');
  const items = (p.items || []).map(function (x) {
    return { name: text_(x.name, 30), ticks: (x.ticks || []).slice(0, 50).map(Boolean) };
  }).filter(function (x) { return x.name && x.ticks.length; });
  if (!items.length) throw new Error('No parts in the checklist');
  let ok = 0, total = 0; const missing = [], now = new Date();
  const checks = items.map(function (x) {
    const good = x.ticks.filter(Boolean).length, need = x.ticks.length;
    ok += good; total += need;
    if (good < need) missing.push(x.name + ' x' + (need - good));
    return [now, id, box.name, x.name, need, good, need - good, by];
  });
  if (p.result === 'done' && ok < total) throw new Error('Tick every part before marking QC done');
  const st = p.result === 'done' ? 'done' : 'not', miss = missing.join(', ');
  // history first, then the box row
  append_('log', [[now, id, box.name, STATUS[st], ok, total, miss, by, remarks]]);
  append_('checks', checks);
  sh.getRange(box.row, 4, 1, 8).setValues([[STATUS[st], ok, total, miss, by, now, remarks, JSON.stringify(items)]]).setFontFamily(FONT);
  sh.getRange(box.row, 4).setBackground(COLOR[st]);
  return get_({ id: id });
}

function saveParts_(p) {
  const seen = {};
  const parts = (p.parts || []).map(function (x) {
    return [text_(x.name, 30), Math.min(50, Math.max(1, Math.floor(Number(x.qty)) || 1))];
  }).filter(function (x) { return x[0]; });
  if (!parts.length) throw new Error('Add at least one part');
  if (parts.length > 40) throw new Error('Maximum 40 different parts');
  parts.forEach(function (x) {
    const k = x[0].toLowerCase();
    if (seen[k]) throw new Error(x[0] + ' is in the list twice');
    seen[k] = true;
  });
  const sh = getTab_('parts'), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 1, n, 2).clearContent();
  sh.getRange(2, 1, parts.length, 2).setValues(parts).setFontFamily(FONT);
  // boxes still waiting for QC get the new total
  const total = parts.reduce(function (n, x) { return n + x[1]; }, 0), bs = getTab_('boxes'), rows = bs.getLastRow() - 1;
  if (rows > 0) {
    const v = bs.getRange(2, 4, rows, 3).getValues();
    bs.getRange(2, 6, rows, 1).setValues(v.map(function (r) { return [r[0] === STATUS.wait ? total : r[2]]; }));
  }
  return readParts_();
}

// ---------- helpers ----------
function getTab_(key) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB[key]);
  if (sh) return sh;
  sh = ss.insertSheet(TAB[key]);
  const h = HEAD[key];
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setFontFamily(FONT);
  sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setBackground('#17204d').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const time = { boxes: [3, 9], log: [1], checks: [1], parts: [] }[key];
  time.forEach(function (c) {
    sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat('dd-mmm-yyyy hh:mm');
    sh.setColumnWidth(c, 140);
  });
  if (key === 'parts') sh.getRange(2, 1, FIRST_PARTS.length, 2).setValues(FIRST_PARTS);
  if (key === 'boxes') { sh.setColumnWidth(2, 170); sh.hideColumns(11); }
  return sh;
}
function append_(key, rows) {
  const sh = getTab_(key), at = sh.getLastRow() + 1, more = at + rows.length - 1 - sh.getMaxRows();
  if (more > 0) sh.insertRowsAfter(sh.getMaxRows(), more + 200);      // the tab is full: add empty rows
  sh.getRange(at, 1, rows.length, rows[0].length).setValues(rows).setFontFamily(FONT);
  return at;
}
function readParts_() {
  const sh = getTab_('parts'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 2).getValues().filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) { return { name: String(r[0]).trim(), qty: Math.min(50, Math.max(1, Math.floor(Number(r[1])) || 1)) }; });
}
function readBoxes_() {
  const sh = getTab_('boxes'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const tz = SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, n, HEAD.boxes.length).getValues().map(function (r, i) {
    let items = [];
    try { items = JSON.parse(r[10] || '[]'); } catch (e) {}
    const s = String(r[3]);
    return {
      row: i + 2, id: String(r[0]).trim().toUpperCase(), name: String(r[1]),
      status: s === STATUS.done ? 'done' : s === STATUS.not ? 'not' : 'wait',
      ok: Number(r[4]) || 0, total: Number(r[5]) || 0, missing: String(r[6]), by: String(r[7]),
      time: r[8] instanceof Date ? Utilities.formatDate(r[8], tz, 'dd MMM, h:mm a') : String(r[8]),
      remarks: String(r[9]), items: items
    };
  }).filter(function (b) { return b.id; });
}
function freshItems_() {
  return readParts_().map(function (x) {
    const t = []; for (let i = 0; i < x.qty; i++) t.push(false);
    return { name: x.name, ticks: t };
  });
}
function cleanId_(v) { return String(v || '').trim().toUpperCase().slice(0, 20); }
/** Plain text only: stops typed text from becoming a sheet formula. */
function text_(v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=+\-@']+/, '').trim().slice(0, max); }
