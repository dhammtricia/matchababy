/**
 * 🍵 Matcha Baby — Google Apps Script backend
 * ------------------------------------------------------------
 * The spreadsheet this script is bound to is the database.
 * Tabs (created automatically): Log, Growth, Health, Mom, Milestones
 * Settings + running timers live in Script Properties so every
 * caregiver's device sees the same baby info and live timers.
 */

const SCHEMA = {
  // Left/Right = nursing minutes per side, or pumped ml per side
  // Amount     = ml (bottle/pump), °C (temp), dose (med)
  // Tag        = side ended on, milk type, diaper color, temp method, sleep spot, food, tummy-time spot
  // Type       = Feed, Sleep, Diaper, Pump, Med, Temp, Note, Tummy
  Log:    ['ID', 'Type', 'Detail', 'Start', 'End', 'Minutes', 'Amount', 'Unit', 'Left', 'Right', 'Tag', 'Notes', 'Caregiver', 'Created'],
  Growth: ['ID', 'Date', 'WeightKg', 'LengthCm', 'HeadCm', 'Notes', 'Caregiver', 'Created'],
  Health: ['ID', 'Kind', 'Title', 'Date', 'Provider', 'NextDue', 'Notes', 'Caregiver', 'Created'],
  Mom:    ['ID', 'Date', 'Mood', 'Pain', 'Bleeding', 'Water', 'SleepHrs', 'Notes', 'Caregiver', 'Created'],
  Milestones: ['ID', 'Key', 'Title', 'Category', 'Date', 'Notes', 'Caregiver', 'Created'],
};
const DATE_COLS = ['Start', 'End', 'Date', 'NextDue', 'Created'];
const LOG_DAYS = 120; // how many days of the Log the app loads (older rows stay in the sheet)

/* ---------------- Web app ---------------- */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Matcha Baby')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .addMetaTag('apple-mobile-web-app-capable', 'yes')
    .addMetaTag('mobile-web-app-capable', 'yes')
    // lets the app open inside your own home page (home.html), which hides Google's blue banner
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Run once from the editor to create the tabs and approve permissions. */
function setup() {
  Object.keys(SCHEMA).forEach(sheet_);
  return 'Matcha Baby sheets are ready 🍵';
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🍵 Matcha Baby')
    .addItem('Set up / repair tabs', 'setup')
    .addItem('Show app link', 'showLink')
    .addToUi();
}

function showLink() {
  const url = ScriptApp.getService().getUrl();
  const html = url
    ? `<p style="font-family:sans-serif">Open this on your iPad, then Share → <b>Add to Home Screen</b>:</p><p><a href="${url}" target="_blank">${url}</a></p>`
    : '<p style="font-family:sans-serif">Deploy first: Extensions → Apps Script → Deploy → New deployment → Web app.</p>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(460).setHeight(160), 'Matcha Baby link');
}

/* ---------------- API (called from Index.html) ---------------- */

function getAll() {
  const p = PropertiesService.getScriptProperties();
  return {
    settings: JSON.parse(p.getProperty('settings') || '{}'),
    timers: JSON.parse(p.getProperty('timers') || '{}'),
    log: rows_('Log', LOG_DAYS),
    growth: rows_('Growth'),
    health: rows_('Health'),
    mom: rows_('Mom'),
    milestones: rows_('Milestones'),
    ssUrl: SpreadsheetApp.getActive().getUrl(),
  };
}

function add(name, obj) {
  check_(name);
  return withLock_(() => {
    const sh = sheet_(name), head = header_(sh);
    obj.ID = obj.ID || 'x' + Utilities.getUuid().replace(/-/g, '').slice(0, 9);
    obj.Created = obj.Created || new Date().toISOString();
    sh.appendRow(head.map(h => toCell_(h, obj[h])));
    return obj.ID;
  });
}

function update(name, id, obj) {
  check_(name);
  return withLock_(() => {
    const sh = sheet_(name), head = header_(sh), row = findRow_(sh, id);
    if (!row) throw new Error('That entry was not found — it may have been deleted on another device.');
    const range = sh.getRange(row, 1, 1, head.length);
    const cur = range.getValues()[0];
    head.forEach((h, i) => {
      if (h in obj && h !== 'ID' && h !== 'Created') cur[i] = toCell_(h, obj[h]);
    });
    range.setValues([cur]);
    return true;
  });
}

function remove(name, id) {
  check_(name);
  return withLock_(() => {
    const sh = sheet_(name), row = findRow_(sh, id);
    if (row) sh.deleteRow(row);
    return true;
  });
}

function saveSettings(s) {
  PropertiesService.getScriptProperties().setProperty('settings', JSON.stringify(s || {}));
  return s;
}

function setTimers(t) {
  PropertiesService.getScriptProperties().setProperty('timers', JSON.stringify(t || {}));
  return t;
}

/* ---------------- Helpers ---------------- */

function check_(name) {
  if (!SCHEMA[name]) throw new Error('Unknown sheet: ' + name);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  const cols = SCHEMA[name];
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, cols.length).setValues([cols]);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@'); // IDs stay text
    cols.forEach((h, i) => {
      if (DATE_COLS.indexOf(h) > -1) sh.getRange(2, i + 1, sh.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd h:mm am/pm');
    });
  } else {
    // add any new columns from future versions without disturbing your data
    const head = header_(sh);
    const missing = cols.filter(h => head.indexOf(h) === -1);
    if (missing.length) sh.getRange(1, head.length + 1, 1, missing.length).setValues([missing]);
  }
  sh.getRange(1, 1, 1, sh.getLastColumn())
    .setFontWeight('bold').setBackground('#DCE5CF').setFontColor('#34402E');
  return sh;
}

function header_(sh) {
  return sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
}

function rows_(name, sinceDays) {
  const sh = sheet_(name), head = header_(sh), last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, head.length).getValues();
  const cutoff = sinceDays ? Date.now() - sinceDays * 864e5 : 0;
  const out = [];
  vals.forEach(r => {
    if (!r[0]) return;
    const o = {};
    head.forEach((h, i) => {
      if (!h) return;
      const v = r[i];
      o[h] = v instanceof Date ? v.toISOString() : v;
    });
    o.ID = String(o.ID);
    if (cutoff && o.Start && new Date(o.Start).getTime() < cutoff) return;
    out.push(o);
  });
  return out;
}

function findRow_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const hit = sh.getRange(2, 1, last - 1, 1).createTextFinder(String(id)).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

function toCell_(h, v) {
  if (v === undefined || v === null || v === '') return '';
  if (DATE_COLS.indexOf(h) > -1) {
    const d = new Date(v);
    return isNaN(d) ? '' : d;
  }
  return v;
}
