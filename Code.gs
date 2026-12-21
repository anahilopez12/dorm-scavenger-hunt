
/**
 * Dorm Scavenger Hunt — points tracker
 * Google Apps Script web app backed by a Google Sheet.
 *
 * Pages (all served from the same web app URL):
 *   <url>                 → submit page (anyone at the school)
 *   <url>?page=scoreboard → live section standings (admins only, kept secret)
 *   <url>?page=admin      → commissioner dashboard (admins only)
 *
 * Sheets this script creates and reads (run setup() once):
 *   Settings   – key / value pairs (event name, admin emails, ...)
 *   Sections   – one section name per row
 *   Categories – what can be photographed and what it is worth
 *   Entries    – every submission (one row per photo)
 */

// ---------- Sheet + column layout ----------

const SHEETS = {
  SETTINGS: 'Settings',
  SECTIONS: 'Sections',
  CATEGORIES: 'Categories',
  ENTRIES: 'Entries',
  OPTIONS: 'Options',
};

// Dropdown lists. Each column of the Options tab is one list; its header must
// match a "Detail asked" type. Edit the tab to add or fix names: no code change needed.
const OPTION_COLS = ['Major', "Men's dorm", "Women's dorm"];

const DEFAULT_OPTIONS = {
  'Major': [
    'Accountancy', 'Aerospace Engineering', 'Africana Studies', 'American Studies', 'Anthropology',
    'Applied and Computational Mathematics and Statistics (ACMS)', 'Arabic', 'Architecture',
    'Art History', 'Arts and Letters Pre-Health', 'Biochemistry', 'Biological Sciences',
    'Business Analytics', 'Chemical Engineering', 'Chemistry', 'Chinese', 'Civil Engineering',
    'Classics', 'Computer Engineering', 'Computer Science', 'Design', 'Economics',
    'Education, Schooling, and Society', 'Electrical Engineering', 'English',
    'Environmental Earth Sciences', 'Environmental Engineering', 'Environmental Sciences',
    'European Studies', 'Film, Television, and Theatre', 'Finance', 'French', 'Gender Studies',
    'German', 'Global Affairs', 'Greek and Roman Civilization', 'History', 'Industrial Engineering',
    'International Economics', 'Italian', 'Japanese', 'Latino Studies', 'Marketing', 'Mathematics',
    'Mechanical Engineering', 'Medieval Studies', 'Music', 'Neuroscience and Behavior', 'Philosophy',
    'Philosophy and Theology', 'Physics', 'Physics-in-Medicine', 'Political Science',
    'Preprofessional Studies', 'Program of Liberal Studies', 'Psychology',
    'Romance Languages and Literatures', 'Russian', 'Science-Business', 'Science-Computing',
    'Science-Education', 'Sociology', 'Spanish', 'Statistics', 'Strategic Management', 'Studio Art',
    'Theology',
  ],
  "Men's dorm": [
    'Alumni', 'Baumer', 'Carroll', 'Coyle', 'Dillon', 'Duncan', 'Dunne', 'Graham', 'Keenan',
    'Keough', 'Knott', 'Morrissey', "O'Neill", 'Siegfried', 'Sorin', 'Stanford', "St. Edward's",
  ],
  "Women's dorm": [
    'Badin', 'Breen-Phillips', 'Cavanaugh', 'Farley', 'Flaherty', 'Grojean', 'Johnson Family',
    'Lewis', 'Lyons', 'McGlinn', 'Pasquerilla East', 'THE PURPLE PALACE', 'Ryan', 'Walsh',
    'Welsh Family',
  ],
};

// Column order of the Entries sheet. Change here and everything follows.
const ENTRY_COLS = [
  'ID', 'Submitted', 'Email', 'Name', 'Section', 'Category', 'Detail',
  'Item count', 'Girls count', 'Points', 'Status', 'Commissioner note', 'Photo ID',
];

const CATEGORY_COLS = ['Category', 'Points', 'Points per girl', 'Detail asked', 'Active'];

// What a category can ask for. "None" hides the detail box on the form.
const DETAIL_TYPES = ['None', 'Major', "Men's dorm", "Women's dorm", 'Other'];

const STATUS = { PENDING: 'Pending', APPROVED: 'Approved', REJECTED: 'Rejected' };

// ---------- Scoring (edit this if your rules change) ----------

/**
 * Points for one photo.
 *   category points × how many of the item are in the photo
 * + points per girl × how many dorm girls are in the photo
 */
function calcPoints(category, itemCount, girlsCount) {
  const items = Math.max(1, Number(itemCount) || 1);
  const girls = Math.max(0, Number(girlsCount) || 0);
  return Number(category.points) * items + Number(category.perGirl) * girls;
}

// ---------- One-time setup ----------

/**
 * Run this once from the Apps Script editor (select "setup" → Run).
 * Creates the four tabs with example rows and a Drive folder for photos.
 * Safe to run again: it never deletes or overwrites existing data.
 */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SPREADSHEET_ID', ss.getId());

  const settings = ensureSheet_(ss, SHEETS.SETTINGS, ['Setting', 'Value', 'Notes']);
  if (settings.getLastRow() < 2) {
    const me = Session.getEffectiveUser().getEmail();
    settings.getRange(2, 1, 5, 3).setValues([
      ['Event name', 'Queen Week Scavenger Hunt', 'Shown at the top of every page'],
      ['Admins', me, 'Emails that can open the commissioner page, comma separated'],
      ['Submissions open', true, 'Set to FALSE to close the hunt'],
      ['Scoreboard counts', 'All except rejected',
        '"All except rejected" updates live; "Approved only" waits for you to approve'],
      ['Max photos per submit', 10, 'How many entries one person can send at once'],
    ]);
  }

  const sections = ensureSheet_(ss, SHEETS.SECTIONS, ['Section']);
  if (sections.getLastRow() < 2) {
    sections.getRange(2, 1, 6, 1).setValues(
      [['Section 2A'], ['Section 2B'], ['Section 3A'], ['Section 3B'], ['Section 4A'], ['Section 4B']]);
  }

  const cats = ensureSheet_(ss, SHEETS.CATEGORIES, CATEGORY_COLS);
  if (cats.getLastRow() < 2) {
    // EXAMPLE categories — replace with your real list.
    cats.getRange(2, 1, 5, 5).setValues([
      ['Grotto Visit', 3, 1, 'None', true],
      ['Snow', 3, 1, 'None', true],
      ['Student with a major', 2, 1, 'Major', true],
      ["Men's dorm sign", 3, 1, "Men's dorm", true],
      ["Women's dorm sign", 3, 1, "Women's dorm", true],
      ['Board Game', 2, 1, 'None', true],
      ['Beanie', 3, 1, 'None', true],
      ['Gloves', 3, 1, 'None', true],
      ['Sunglasses', 2, 1, 'None', true]
    ]);
  }
  // Dropdowns on the Categories tab so the values stay valid.
  cats.getRange('D2:D500').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(DETAIL_TYPES, true).build());
  cats.getRange('E2:E500').insertCheckboxes();

  const opts = ensureSheet_(ss, SHEETS.OPTIONS, OPTION_COLS);
  if (opts.getLastRow() < 2) {
    const lists = OPTION_COLS.map(c => DEFAULT_OPTIONS[c] || []);
    const n = Math.max.apply(null, lists.map(l => l.length));
    const grid = [];
    for (let i = 0; i < n; i++) grid.push(lists.map(l => l[i] || ''));
    opts.getRange(2, 1, n, OPTION_COLS.length).setValues(grid);
    opts.autoResizeColumns(1, OPTION_COLS.length);
  }

  const entries = ensureSheet_(ss, SHEETS.ENTRIES, ENTRY_COLS);
  entries.getRange('K2:K').setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList([STATUS.PENDING, STATUS.APPROVED, STATUS.REJECTED], true).build());

  if (!props.getProperty('PHOTO_FOLDER_ID')) {
    const folder = DriveApp.createFolder('Scavenger Hunt Photos');
    props.setProperty('PHOTO_FOLDER_ID', folder.getId());
  }

  const sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && sheet1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sheet1);

  SpreadsheetApp.flush();
  Logger.log('Setup done. Now Deploy → New deployment → Web app.');
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ---------- Web app routing ----------

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) || 'submit';
  const file = { submit: 'Submit', scoreboard: 'Scoreboard', admin: 'Admin' }[page] || 'Submit';
  const t = HtmlService.createTemplateFromFile(file);
  t.appUrl = ScriptApp.getService().getUrl();
  t.eventName = getSettings_()['Event name'] || 'Scavenger Hunt';
  return t.evaluate()
    .setTitle(t.eventName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/** Lets the HTML files share Styles.html with <?!= include('Styles') ?>. */
function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

// ---------- Reading the config tabs ----------

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Run setup() from the Apps Script editor first.');
  return SpreadsheetApp.openById(id);
}

function sheet_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Missing tab "' + name + '". Run setup() again.');
  return sh;
}

function getSettings_() {
  try {
    const rows = sheet_(SHEETS.SETTINGS).getDataRange().getValues().slice(1);
    const out = {};
    rows.forEach(r => { if (r[0]) out[String(r[0]).trim()] = r[1]; });
    return out;
  } catch (err) {
    return {};
  }
}

function getSections_() {
  return sheet_(SHEETS.SECTIONS).getDataRange().getValues().slice(1)
    .map(r => String(r[0]).trim()).filter(Boolean);
}

function getCategories_(includeInactive) {
  return sheet_(SHEETS.CATEGORIES).getDataRange().getValues().slice(1)
    .filter(r => String(r[0]).trim())
    .map(r => ({
      name: String(r[0]).trim(),
      points: Number(r[1]) || 0,
      perGirl: r[2] === '' ? 1 : Number(r[2]) || 0,
      detail: DETAIL_TYPES.indexOf(r[3]) >= 0 ? r[3] : 'None',
      active: r[4] !== false && String(r[4]).toUpperCase() !== 'FALSE',
    }))
    .filter(c => includeInactive || c.active);
}

/** {"Major": [...], "Men's dorm": [...], ...} from the Options tab. Missing tab → no dropdowns. */
function getOptions_() {
  const sh = ss_().getSheetByName(SHEETS.OPTIONS);
  if (!sh || sh.getLastRow() < 2) return {};
  const values = sh.getDataRange().getValues();
  const out = {};
  values[0].forEach((head, col) => {
    const key = String(head).trim();
    if (!key) return;
    const seen = {};
    out[key] = values.slice(1).map(r => String(r[col]).trim())
      .filter(v => v && !seen[v] && (seen[v] = true))
      .sort((a, b) => a.localeCompare(b));
  });
  return out;
}

function isAdmin_() {
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  if (!email) return false;
  const admins = String(getSettings_()['Admins'] || '')
    .split(/[,\s]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
  const owner = Session.getEffectiveUser().getEmail().toLowerCase();
  return email === owner || admins.indexOf(email) >= 0;
}

function requireAdmin_() {
  if (!isAdmin_()) throw new Error('Only the commissioner can do that.');
}

function truthy_(v) {
  return v === true || String(v).toUpperCase() === 'TRUE';
}

// ---------- Called from the submit page ----------

/** Everything the submit page needs to draw its form. */
function getFormConfig() {
  const s = getSettings_();
  return {
    eventName: s['Event name'] || 'Scavenger Hunt',
    open: s['Submissions open'] === '' ? true : truthy_(s['Submissions open']),
    maxPhotos: Number(s['Max photos per submit']) || 10,
    sections: getSections_(),
    categories: getCategories_(false),
    options: getOptions_(),
    email: Session.getActiveUser().getEmail() || '',
  };
}

/**
 * Save one photo entry. The page calls this once per photo so a slow
 * upload never loses the whole batch.
 * entry = {name, section, category, detail, itemCount, girlsCount, photoData, photoType}
 */
function submitEntry(entry) {
  const cfg = getFormConfig();
  if (!cfg.open) throw new Error('Submissions are closed.');

  const name = String(entry.name || '').trim().slice(0, 80);
  if (!name) throw new Error('Add your name.');
  if (cfg.sections.indexOf(entry.section) < 0) throw new Error('Pick your section.');
  const cat = cfg.categories.filter(c => c.name === entry.category)[0];
  if (!cat) throw new Error('Pick a category from the list.');
  const detail = String(entry.detail || '').trim().slice(0, 120);
  if (cat.detail !== 'None' && !detail) throw new Error('Fill in the ' + cat.detail.toLowerCase() + '.');
  const allowed = cfg.options[cat.detail];
  if (allowed && allowed.length && allowed.indexOf(detail) < 0) {
    throw new Error('Pick the ' + cat.detail.toLowerCase() + ' from the list.');
  }
  const itemCount = Math.min(50, Math.max(1, parseInt(entry.itemCount, 10) || 1));
  const girlsCount = Math.min(100, Math.max(0, parseInt(entry.girlsCount, 10) || 0));
  if (!entry.photoData) throw new Error('Add a photo.');

  const id = Utilities.getUuid().slice(0, 8);
  const type = /^image\/(jpeg|png|webp|gif)$/.test(entry.photoType) ? entry.photoType : 'image/jpeg';
  const bytes = Utilities.base64Decode(String(entry.photoData).replace(/^data:[^,]+,/, ''));
  if (bytes.length > 8 * 1024 * 1024) throw new Error('That photo is too large.');
  const folderId = PropertiesService.getScriptProperties().getProperty('PHOTO_FOLDER_ID');
  const file = DriveApp.getFolderById(folderId).createFile(
    Utilities.newBlob(bytes, type, [entry.section, cat.name, id].join(' - ') + '.jpg'));

  const points = calcPoints(cat, itemCount, girlsCount);
  const row = [
    id, new Date(), Session.getActiveUser().getEmail() || '', name, entry.section,
    cat.name, detail, itemCount, girlsCount, points, STATUS.PENDING, '', file.getId(),
  ];

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    sheet_(SHEETS.ENTRIES).appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return { id: id, points: points };
}

// ---------- Scoreboard ----------

function countsTowardScore_(status) {
  const mode = String(getSettings_()['Scoreboard counts'] || '').toLowerCase();
  if (mode.indexOf('approved only') >= 0) return status === STATUS.APPROVED;
  return status !== STATUS.REJECTED;
}

function readEntries_() {
  const sh = sheet_(SHEETS.ENTRIES);
  const values = sh.getDataRange().getValues();
  const head = values[0];
  const idx = {};
  ENTRY_COLS.forEach(c => { idx[c] = head.indexOf(c); });
  return values.slice(1).filter(r => r[idx['ID']]).map((r, i) => ({
    row: i + 2,
    id: String(r[idx['ID']]),
    submitted: r[idx['Submitted']] instanceof Date ? r[idx['Submitted']].toISOString() : String(r[idx['Submitted']]),
    email: String(r[idx['Email']]),
    name: String(r[idx['Name']]),
    section: String(r[idx['Section']]),
    category: String(r[idx['Category']]),
    detail: String(r[idx['Detail']]),
    itemCount: Number(r[idx['Item count']]) || 1,
    girlsCount: Number(r[idx['Girls count']]) || 0,
    points: Number(r[idx['Points']]) || 0,
    status: String(r[idx['Status']]) || STATUS.PENDING,
    note: String(r[idx['Commissioner note']]),
    photoId: String(r[idx['Photo ID']]),
  }));
}

/** Totals per section. Commissioner only: the standings are kept secret. */
function getScoreboard() {
  requireAdmin_();
  const sections = getSections_();
  const totals = {};
  sections.forEach(s => { totals[s] = { section: s, points: 0, entries: 0 }; });
  readEntries_().forEach(e => {
    if (!totals[e.section] || !countsTowardScore_(e.status)) return;
    totals[e.section].points += e.points;
    totals[e.section].entries += 1;
  });
  const s = getSettings_();
  return {
    eventName: s['Event name'] || 'Scavenger Hunt',
    mode: s['Scoreboard counts'] || 'All except rejected',
    updated: new Date().toISOString(),
    standings: Object.keys(totals).map(k => totals[k]).sort((a, b) => b.points - a.points),
  };
}

// ---------- Commissioner (admin) ----------

function amIAdmin() {
  return { admin: isAdmin_(), email: Session.getActiveUser().getEmail() || '' };
}

/** All entries plus a duplicate flag, newest first. */
function getAdminData() {
  requireAdmin_();
  const entries = readEntries_();
  // Flag possible repeats: same section + category + detail, not rejected.
  const seen = {};
  entries.forEach(e => {
    if (e.status === STATUS.REJECTED) return;
    const key = [e.section, e.category, e.detail.toLowerCase().replace(/\s+/g, ' ').trim()].join('|');
    (seen[key] = seen[key] || []).push(e.id);
  });
  entries.forEach(e => {
    const key = [e.section, e.category, e.detail.toLowerCase().replace(/\s+/g, ' ').trim()].join('|');
    e.possibleDuplicate = e.status !== STATUS.REJECTED && (seen[key] || []).length > 1;
  });
  entries.reverse();
  return {
    entries: entries,
    sections: getSections_(),
    categories: getCategories_(true),
    options: getOptions_(),
    settings: getSettings_(),
    scoreboard: getScoreboard(),
  };
}

/** Change one entry. fields may include status, note, points, girlsCount, itemCount, detail, category. */
function updateEntry(id, fields) {
  requireAdmin_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEETS.ENTRIES);
    const entry = readEntries_().filter(e => e.id === id)[0];
    if (!entry) throw new Error('Entry not found. Refresh and try again.');
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const set = (col, val) => sh.getRange(entry.row, head.indexOf(col) + 1).setValue(val);

    if (fields.status && [STATUS.PENDING, STATUS.APPROVED, STATUS.REJECTED].indexOf(fields.status) >= 0) {
      set('Status', fields.status);
    }
    if (fields.note !== undefined) set('Commissioner note', String(fields.note).slice(0, 300));
    if (fields.detail !== undefined) set('Detail', String(fields.detail).slice(0, 120));

    // Recalculate points if counts or category changed, unless points were typed in directly.
    let recalc = false;
    let itemCount = entry.itemCount, girlsCount = entry.girlsCount, catName = entry.category;
    if (fields.itemCount !== undefined) { itemCount = Math.max(1, parseInt(fields.itemCount, 10) || 1); set('Item count', itemCount); recalc = true; }
    if (fields.girlsCount !== undefined) { girlsCount = Math.max(0, parseInt(fields.girlsCount, 10) || 0); set('Girls count', girlsCount); recalc = true; }
    if (fields.category !== undefined) { catName = fields.category; set('Category', catName); recalc = true; }
    if (fields.points !== undefined && fields.points !== '') {
      set('Points', Number(fields.points) || 0);
    } else if (recalc) {
      const cat = getCategories_(true).filter(c => c.name === catName)[0];
      if (cat) set('Points', calcPoints(cat, itemCount, girlsCount));
    }
  } finally {
    lock.releaseLock();
  }
  return getAdminData();
}

/** Approve or reject many entries at once. */
function bulkStatus(ids, status) {
  requireAdmin_();
  if ([STATUS.PENDING, STATUS.APPROVED, STATUS.REJECTED].indexOf(status) < 0) throw new Error('Unknown status.');
  const sh = sheet_(SHEETS.ENTRIES);
  const col = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].indexOf('Status') + 1;
  const want = {};
  ids.forEach(id => { want[id] = true; });
  readEntries_().forEach(e => { if (want[e.id]) sh.getRange(e.row, col).setValue(status); });
  return getAdminData();
}

/** The photo for one entry, as a data URL the admin page can show. */
function getPhoto(photoId) {
  requireAdmin_();
  const blob = DriveApp.getFileById(photoId).getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

/** Recalculate every entry's points from the Categories tab (after you change point values). */
function recalculateAll() {
  requireAdmin_();
  const cats = {};
  getCategories_(true).forEach(c => { cats[c.name] = c; });
  const sh = sheet_(SHEETS.ENTRIES);
  const col = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].indexOf('Points') + 1;
  readEntries_().forEach(e => {
    const c = cats[e.category];
    if (c) sh.getRange(e.row, col).setValue(calcPoints(c, e.itemCount, e.girlsCount));
  });
  return getAdminData();
}

/** Link to the spreadsheet, for the admin page header. */
function getSheetUrl() {
  requireAdmin_();
  return ss_().getUrl();
}
