/**
 * COGNOQUEST KIT QC  -  Google Apps Script backend  (file name: Code.gs)
 * Paste this in your Google Sheet: Extensions > Apps Script.
 * The webpage (index.html) is hosted on Vercel and calls this script's /exec link.
 * After every change: Deploy > Manage deployments > pencil > New version > Deploy.
 * Deployment settings: Execute as "Me", Who has access "Anyone".
 * The link is public: PIN below protects the dashboard. The QR result page needs no PIN.
 */

// The dashboard asks for this PIN once per phone/laptop. After changing it, deploy a new version.
const PIN = '1234';

// Optional: a second PIN, needed only to change kit items or the box number, or to delete boxes.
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
const ID_PREFIX = 'CQ';          // boxes are numbered CQ1, CQ2 ...
const TAB = { summary: 'Summary', boxes: 'Boxes', log: 'QC Log', checks: 'Part Checks', parts: 'Kit Parts', deleted: 'Deleted boxes' };
const HEAD = {
  boxes:  ['Box ID', 'Box name', 'Created', 'QC status', 'Parts OK', 'Parts total', 'Missing parts', 'Checked by', 'QC time', 'Remarks', 'App data (do not edit)'],
  log:    ['QC time', 'Box ID', 'Box name', 'Result', 'Parts OK', 'Parts total', 'Missing parts', 'Checked by', 'Remarks'],
  checks: ['QC time', 'Box ID', 'Box name', 'Component', 'Needed', 'OK', 'Not OK', 'Checked by'],
  parts:  ['Component', 'Quantity in one kit'],
  deleted: ['Box ID', 'Box name', 'Created', 'QC status', 'Parts OK', 'Parts total', 'Missing parts', 'Checked by', 'QC time', 'Remarks', 'App data (do not edit)', 'Deleted on']
};
const STATUS = { wait: 'WAITING', done: 'QC DONE', not: 'NOT DONE' };
// strong = the status cell, soft = the rest of the row, ink = text
const COLOR = {
  wait: { strong: '#ffd666', soft: '#fff8e1', ink: '#6b4600' },
  done: { strong: '#5fd3a0', soft: '#e8f8f0', ink: '#064d33' },
  not:  { strong: '#f58a84', soft: '#fdeceb', ink: '#7d1511' },
  head: '#17204d', blue: '#2b43e0', blueSoft: '#e6eaff', line: '#d5dbeb', gray: '#59628a'
};
// Column widths, centred columns, date columns and tab colour of each tab
const LOOK = {
  boxes:   { width: [90, 180, 150, 120, 90, 90, 240, 130, 150, 240, 120], mid: [1, 4, 5, 6], time: [3, 9], tab: '#2b43e0' },
  log:     { width: [150, 90, 180, 120, 90, 90, 240, 130, 240], mid: [2, 4, 5, 6], time: [1], tab: '#0a7d53' },
  checks:  { width: [150, 90, 180, 160, 80, 80, 80, 130], mid: [2, 5, 6, 7], time: [1], tab: '#0a7d53' },
  parts:   { width: [220, 170], mid: [2], time: [], tab: '#ff8c00' },
  deleted: { width: [90, 180, 150, 120, 90, 90, 240, 130, 150, 240, 120, 150], mid: [1, 4, 5, 6], time: [3, 9, 12], tab: '#59628a' }
};
const LOOK_VERSION = '4';        // a new number restyles the whole sheet the next time the page is opened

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
  SpreadsheetApp.getUi().createMenu('Kit QC')
    .addItem('Create or restyle tabs', 'createTabs')
    .addItem('Refresh summary', 'refreshSummary')
    .addToUi();
}

/** Keeps the Summary right when someone edits the Boxes tab by hand. */
function onEdit(e) {
  if (e && e.range && e.range.getSheet().getName() === TAB.boxes) refreshSummary();
}

/** The menu button: creates any missing tabs, applies the colors and says when it is done. */
function createTabs() {
  setup();
  SpreadsheetApp.getUi().alert('Ready. Open the Summary tab to see all results.');
}

/** Creates the tabs and applies the design. Keeps all data. */
function setup() {
  ['boxes', 'log', 'checks', 'parts'].forEach(function (key) { getTab_(key); style_(key); });
  shortIds_('boxes', 1); shortIds_('log', 2); shortIds_('checks', 2);
  refreshSummary();
  hideOld_();
  PropertiesService.getScriptProperties().setProperty('look', LOOK_VERSION);
}

/** Hides backup tabs from earlier resets, deleted boxes and an empty Sheet1. To see one again: View > Hidden sheets. */
function hideOld_() {
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    const name = sh.getName(), old = name.indexOf('Boxes until ') === 0 || name === TAB.deleted || (name === 'Sheet1' && sh.getLastRow() === 0);
    if (old && !sh.isSheetHidden()) sh.hideSheet();
  });
}

/** Rewrites older numbers like CQ001 as CQ1. Old stickers keep working. */
function shortIds_(key, col) {
  const sh = getTab_(key), n = sh.getLastRow() - 1; if (n < 1) return;
  const range = sh.getRange(2, col, n, 1);
  range.setValues(range.getValues().map(function (r) { return [cleanId_(r[0])]; }));
}

/** Every request from the webpage goes through this function. Always returns JSON text. */
function api(action, json, pin) {
  try {
    if (action === 'view') return JSON.stringify({ ok: true, data: view_(JSON.parse(json || '{}')) });      // public, no PIN
    if (PIN && String(pin || '') !== String(PIN)) return JSON.stringify({ ok: false, needPin: true, error: 'Wrong PIN' });
    const p = JSON.parse(json || '{}');
    if (['saveParts', 'setNext', 'remove'].indexOf(action) >= 0 && ADMIN_PIN && String(p.adminPin || '') !== String(ADMIN_PIN)) return JSON.stringify({ ok: false, needAdmin: true, error: 'Wrong admin PIN' });
    const actions = { load: load_, get: get_, create: create_, saveQc: saveQc_, saveParts: saveParts_, setNext: setNext_, remove: remove_ };
    if (!Object.prototype.hasOwnProperty.call(actions, action)) throw new Error('Unknown action');
    if (action === 'get') return JSON.stringify({ ok: true, data: get_(p) });
    // one save at a time, so two phones never get the same box number
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const data = actions[action](p);
      if (action !== 'load') try { refreshSummary(); } catch (e) { console.error(e); }      // the save itself already worked
      SpreadsheetApp.flush();
      return JSON.stringify({ ok: true, data: data });
    } finally { lock.releaseLock(); }
  } catch (e) {
    return JSON.stringify({ ok: false, error: String(e && e.message || e) });
  }
}

// ---------- actions ----------
function load_() {
  if (PropertiesService.getScriptProperties().getProperty('look') !== LOOK_VERSION) setup();   // styles older sheets once
  const boxes = readBoxes_();
  return { parts: readParts_(), boxes: boxes, next: lastNo_(boxes) + 1, sheet: SpreadsheetApp.getActiveSpreadsheet().getName() };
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
  const data = load_();      // also makes the new empty Boxes tab
  hideOld_();
  return data;
}

/** Deletes boxes from the Boxes tab. A copy goes to the hidden "Deleted boxes" tab. QC history stays. */
function remove_(p) {
  const want = {}; (p.ids || []).forEach(function (id) { want[cleanId_(id)] = true; });
  const sh = getTab_('boxes'), all = readBoxes_(), gone = all.filter(function (b) { return want[b.id]; });
  if (!gone.length) throw new Error('These boxes are no longer in the sheet. Press Refresh.');
  const raw = sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.boxes.length).getValues(), now = new Date();
  append_('deleted', gone.map(function (b) { return raw[b.row - 2].concat([now]); }));
  PropertiesService.getScriptProperties().setProperty('lastNo', String(lastNo_(all)));      // deleted numbers are not used again
  if (sh.getMaxRows() - 1 <= gone.length) sh.insertRowsAfter(sh.getMaxRows(), 100);         // Sheets must keep one empty row
  for (let end = gone.length - 1; end >= 0;) {                                              // from the bottom, in blocks
    let start = end;
    while (start > 0 && gone[start - 1].row === gone[start].row - 1) start--;
    sh.deleteRows(gone[start].row, end - start + 1);
    end = start - 1;
  }
  return load_();
}

/** What anyone sees after scanning the QR sticker. Leaves out the checker's name and the remarks. */
function view_(p) {
  const id = cleanId_(p.id), b = readBoxes_().filter(function (x) { return x.id === id; })[0];
  if (!b) return { id: id, found: false };
  return { id: b.id, found: true, name: b.name, status: b.status, ok: b.ok, total: b.total, time: b.time,
    parts: b.items.map(function (x) { return { name: x.name, ok: x.ticks.filter(Boolean).length, need: x.ticks.length }; }) };
}

function get_(p) {
  const id = cleanId_(p.id);
  const box = readBoxes_().filter(function (b) { return b.id === id; })[0];
  if (!box) throw new Error('Box ' + id + ' is not in the sheet');
  if (!box.items.length) box.items = freshItems_();
  return box;
}

function create_(p) {
  const name = text_(p.name, 24) || 'CognoQuest Box';
  const count = Math.floor(Number(p.count));
  if (!(count >= 1 && count <= 100)) throw new Error('Make 1 to 100 boxes at a time');
  const props = PropertiesService.getScriptProperties();
  const last = lastNo_(readBoxes_());                      // a number is reused only after a reset
  const total = readParts_().reduce(function (n, x) { return n + x.qty; }, 0);
  const now = new Date(), rows = [], made = [];
  for (let i = 1; i <= count; i++) {
    const no = last + i, id = ID_PREFIX + no;
    rows.push([id, name + ' ' + no, now, STATUS.wait, 0, total, '', '', '', '', '']);
    made.push(id);
  }
  append_('boxes', rows);
  props.setProperty('lastNo', String(last + count));
  return readBoxes_().filter(function (b) { return made.indexOf(b.id) >= 0; });
}

function saveQc_(p) {
  const id = cleanId_(p.id), sh = getTab_('boxes');
  const box = readBoxes_().filter(function (b) { return b.id === id; })[0];
  if (!box) throw new Error('Box ' + id + ' is not in the sheet');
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
  sh = ss.insertSheet(TAB[key], ss.getSheets().length);
  if (key === 'parts') sh.getRange(2, 1, FIRST_PARTS.length, 2).setValues(FIRST_PARTS);
  style_(key);
  if (key === 'deleted') sh.hideSheet();
  return sh;
}

/** Applies the design of one tab: header, widths and colors that follow the status. */
function style_(key) {
  const sh = getTab_(key), h = HEAD[key], look = LOOK[key], rows = sh.getMaxRows();
  sh.getRange(1, 1, rows, sh.getMaxColumns()).setFontFamily(FONT).setVerticalAlignment('middle');
  sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold').setFontSize(11).setBackground(COLOR.head).setFontColor('#ffffff').setWrap(true);
  sh.setRowHeight(1, 40).setFrozenRows(1);
  sh.setTabColor(look.tab);
  look.width.forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  look.mid.forEach(function (c) { sh.getRange(1, c, rows, 1).setHorizontalAlignment('center'); });
  look.time.forEach(function (c) { sh.getRange(2, c, rows - 1, 1).setNumberFormat('dd-mmm-yyyy hh:mm').setHorizontalAlignment('left'); });
  if (key === 'boxes' || key === 'deleted') sh.hideColumns(11);
  const rules = [];
  function rule(formula, range, bg, ink, bold) {
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(bg).setFontColor(ink).setBold(!!bold).setRanges([range]).build());
  }
  if (key === 'boxes' || key === 'log') ['wait', 'done', 'not'].forEach(function (s) {      // the first matching rule wins
    const f = '=$D2="' + STATUS[s] + '"';
    sh.getRange(2, 4, rows - 1, 1).setBackground(null);                                     // removes the old fixed colors
    rule(f, sh.getRange(2, 4, rows - 1, 1), COLOR[s].strong, COLOR[s].ink, true);
    rule(f, sh.getRange(2, 1, rows - 1, h.length), COLOR[s].soft, '#141b3c');
  });
  if (key === 'checks') {
    rule('=$G2>0', sh.getRange(2, 7, rows - 1, 1), COLOR.not.strong, COLOR.not.ink, true);
    rule('=$G2>0', sh.getRange(2, 1, rows - 1, h.length), COLOR.not.soft, '#141b3c');
    rule('=$A2<>""', sh.getRange(2, 1, rows - 1, h.length), COLOR.done.soft, '#141b3c');
  }
  if (key === 'parts') rule('=$A2<>""', sh.getRange(2, 1, rows - 1, 2), '#fff3e0', '#141b3c');
  sh.setConditionalFormatRules(rules);
}

/** Rebuilds the Summary tab: totals, progress, missing parts and boxes to fix. */
function refreshSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), boxes = readBoxes_(), W = 6;      // column A is a margin
  const n = { wait: 0, done: 0, not: 0 }; boxes.forEach(function (b) { n[b.status]++; });
  const pct = boxes.length ? Math.floor(n.done / boxes.length * 100) : 0, bar = Math.round(pct / 4);
  const fix = boxes.filter(function (b) { return b.status === 'not'; }), parts = {};
  fix.forEach(function (b) { b.items.forEach(function (x) {
    const m = x.ticks.filter(function (t) { return !t; }).length; if (!m) return;
    const k = x.name; parts[k] = parts[k] || [0, 0]; parts[k][0] += m; parts[k][1]++;
  }); });
  const v = [], bg = [], ink = [], size = [], bold = [], mid = [];
  // one line of the page; colors may be one value or one per cell
  function line(cells, back, color, px, strong, align) {
    const at = function (x, i, none) { return Array.isArray(x) ? (x[i] || none) : (x || none); };
    const a = [], b = [], c = [];
    for (let i = 0; i < W; i++) { a.push(i && cells[i - 1] !== undefined ? cells[i - 1] : ''); b.push(i ? at(back, i - 1, '#ffffff') : '#ffffff'); c.push(i ? at(color, i - 1, '#141b3c') : '#141b3c'); }
    v.push(a); bg.push(b); ink.push(c); size.push(Array(W).fill(px || 10)); bold.push(Array(W).fill(strong ? 'bold' : 'normal')); mid.push(Array(W).fill(align || 'left'));
  }
  const tz = ss.getSpreadsheetTimeZone(), five = function (x) { return Array(5).fill(x); };
  line(['CognoQuest Kit QC'], five(COLOR.head), '#ffffff', 18, true);
  line(['Updated ' + Utilities.formatDate(new Date(), tz, 'dd MMM yyyy, h:mm a')], five(COLOR.head), '#c5ccef');
  line([]);
  const tileBg = [COLOR.blueSoft, COLOR.wait.strong, COLOR.done.strong, COLOR.not.strong, COLOR.blue], tileInk = [COLOR.blue, COLOR.wait.ink, COLOR.done.ink, COLOR.not.ink, '#ffffff'];
  line(['All boxes', 'Waiting', 'QC done', 'Not done', 'Finished'], tileBg, tileInk, 11, true, 'center');
  line([boxes.length, n.wait, n.done, n.not, pct / 100], tileBg, tileInk, 28, true, 'center');
  line([]);
  line([new Array(bar + 1).join('█') + new Array(26 - bar).join('░') + '  ' + n.done + ' of ' + boxes.length + ' boxes are QC done'], '', '#0a7d53', 12, true);
  line([]);
  line(['Parts missing now'], '', COLOR.head, 14, true);
  const names = Object.keys(parts).sort(function (a, b) { return parts[b][0] - parts[a][0]; });
  if (names.length) {
    line(['Part', 'Pieces missing', 'Boxes affected'], [COLOR.head, COLOR.head, COLOR.head], '#ffffff', 10, true);
    names.slice(0, 40).forEach(function (k) { line([k, parts[k][0], parts[k][1]], [COLOR.not.soft, COLOR.not.soft, COLOR.not.soft]); });
  } else line(['No missing parts'], [COLOR.done.soft, COLOR.done.soft, COLOR.done.soft], COLOR.done.ink);
  line([]);
  line(['Boxes to fix'], '', COLOR.head, 14, true);
  if (fix.length) {
    line(['Box ID', 'Box name', 'Missing parts', 'Checked by', 'QC time'], five(COLOR.head), '#ffffff', 10, true);
    fix.slice(-50).reverse().forEach(function (b) { line([b.id, b.name, b.missing || b.remarks || 'See remarks', b.by, b.time], five(COLOR.not.soft)); });
    if (fix.length > 50) line(['and ' + (fix.length - 50) + ' more in the Boxes tab'], '', COLOR.gray);
  } else line(['No boxes to fix'], [COLOR.done.soft, COLOR.done.soft, COLOR.done.soft], COLOR.done.ink);

  let sh = ss.getSheetByName(TAB.summary);
  if (!sh) {
    sh = ss.insertSheet(TAB.summary, 0);
    sh.setTabColor(COLOR.head).setHiddenGridlines(true).setColumnWidth(1, 24);
    [150, 170, 230, 150, 150].forEach(function (w, i) { sh.setColumnWidth(i + 2, w); });
    sh.setRowHeight(1, 46).setRowHeight(5, 58);
  }
  sh.clear();
  sh.getRange(9, 6, v.length - 8, 1).setNumberFormat('@');      // keeps the QC time exactly as written
  sh.getRange(1, 1, v.length, W).setValues(v).setBackgrounds(bg).setFontColors(ink).setFontSizes(size).setFontWeights(bold).setHorizontalAlignments(mid)
    .setFontFamily(FONT).setVerticalAlignment('middle');
  sh.getRange(5, 6).setNumberFormat('0%');
}
function append_(key, rows) {
  const sh = getTab_(key), at = sh.getLastRow() + 1, more = at + rows.length - 1 - sh.getMaxRows();
  if (more > 0) { sh.insertRowsAfter(sh.getMaxRows(), more + 200); style_(key); }      // the tab is full: add empty rows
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
      row: i + 2, id: cleanId_(r[0]), name: String(r[1]),
      status: s === STATUS.done ? 'done' : s === STATUS.not ? 'not' : 'wait',
      ok: Number(r[4]) || 0, total: Number(r[5]) || 0, missing: String(r[6]), by: String(r[7]),
      time: r[8] instanceof Date ? Utilities.formatDate(r[8], tz, 'dd MMM yyyy, h:mm a') : String(r[8]),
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
/** CQ001, cq1 and CQ1 are the same box. */
function cleanId_(v) { return String(v || '').trim().toUpperCase().slice(0, 20).replace(/^([A-Z]+)0+(?=\d)/, '$1'); }
/** Plain text only: stops typed text from becoming a sheet formula. */
function text_(v, max) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^[=+\-@']+/, '').trim().slice(0, max); }
