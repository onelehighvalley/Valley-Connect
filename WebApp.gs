// Valley Connect: Apps Script web app behind the QR code.
// Serves Page.html and returns data read from this spreadsheet:
// the Services sheet (weekly schedule),
// the Flyers sheet (listed PDFs/images) and the Media folder (event flyers).
//
// Security model
// - Deployed as "Execute as: Me", "Who has access: Anyone". Every function
//   below whose name does not end in "_" can be called by any visitor through
//   google.script.run, with the owner's permissions.
// - Visitor functions: getPageData, getFlyerFile, submitRequest. They take no
//   identity (visitors are anonymous) and are limited by design: read-only
//   published data, an allowlist of files, and a validated, rate-limited form.
// - Every other public function is owner-only (ownerOnly_) or a trigger that
//   checks its own event (onEdit, dailyBackup).
// - The request email address lives in Script Properties (REQUEST_EMAIL).

const MAX_FILE_SIZE = 20 * 1024 * 1024; // 20 MB
const MAX_EVENTS = 12; // max event flyers returned from the Media folder, newest first
const MAX_REQUESTS_PER_HOUR = 20; // public form cap per hour
const MAX_REQUESTS_PER_DAY = 50;  // public form cap per day (consumer Gmail sends 100 emails/day)
const PAGE_CACHE_KEY = 'page-data';
const PAGE_CACHE_SECONDS = 300;   // visitors see sheet changes within 5 minutes
const FLYER_TYPES = ['application/pdf', 'image/png', 'image/jpeg', 'image/gif', 'image/webp']; // no SVG
const MAX_ERROR_EMAILS_PER_DAY = 10; // cap on automatic error notices per day (shares the Gmail quota)

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Page')
    .setTitle('Valley Connect')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT); // no framing by other sites
}

// Throws unless the person running the function is the owner (the account the
// script runs as). Anonymous web visitors have no active email; signed-in
// visitors from other accounts have a different one.
function ownerOnly_() {
  const active = Session.getActiveUser().getEmail();
  const owner = Session.getEffectiveUser().getEmail();
  if (!active || active !== owner) {
    throw new Error('Only the owner can run this, from the Apps Script editor.');
  }
}

// Creates the Flyers sheet with its header row. No-op if it already exists.
function setupFlyersTab() {
  ownerOnly_();
  const ss = SpreadsheetApp.getActive();
  if (ss.getSheetByName('Flyers')) return;

  const sheet = ss.insertSheet('Flyers');
  sheet.getRange('A1:D1')
    .setValues([['Flyer title', 'Spanish title', 'Google Drive link', 'Show?']])
    .setFontWeight('bold');
  sheet.getRange('A2:D2')
    .setValues([['Community Resource Guide', 'Guía de Recursos Comunitarios', 'paste the Drive link here', 'No']]);
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, 3, 280);
}

// Adds the "Media folder" row to Settings. The folder itself is made by hand
// in Drive (the script only has read access to Drive); paste its link in column B.
function setupMediaFolder() {
  ownerOnly_();
  const ss = SpreadsheetApp.getActive();
  const link = readSettings_(ss)['Media folder'];
  if (getFileId_(link)) {
    DriveApp.getFolderById(getFileId_(link)); // throws if the link is wrong or not shared with you
    Logger.log('The Media folder link works.');
    return;
  }
  if (link === undefined) {
    ss.getSheetByName('Settings').appendRow(['Media folder', 'paste the folder link here',
      'Drop event flyers here (PDF or picture). Delete or move a file to take it off the page.']);
  }
  Logger.log('Make a folder in Drive and paste its link in Settings, row "Media folder", column B.');
}

// ---------------------------------------------------------------------------
// Tracker sheet (sheet-only, never sent to the page)
// One row per organization. Status is a formula on Last confirmed:
//   Up to date   = confirmed within N days
//   Due soon     = within 7 days of N
//   Call needed  = blank or older than N days
// N comes from Settings "Check every (days)", default 30.
// onEdit stamps Last confirmed when an organization's Services row changes.
// ---------------------------------------------------------------------------

const TRACKER_STATUS = ['Up to date', 'Due soon', 'Call needed'];

// Adds a Tracker row for each Services organization not already listed,
// then rewrites the Status formulas and colors. Append-only; safe to rerun.
function setupTracker() {
  ownerOnly_();
  const ss = SpreadsheetApp.getActive();
  let tracker = ss.getSheetByName('Tracker');
  if (!tracker) {
    tracker = ss.insertSheet('Tracker');
    tracker.getRange('A1:H1').setValues([['Organization', 'Contact name', 'Email', 'Phone',
      'Language (EN/ES)', 'Active?', 'Status', 'Last confirmed']]);
  }
  const headers = headersOf_(tracker);
  const orgCol = headers.indexOf('organization') + 1;
  const phoneCol = headers.indexOf('phone') + 1;
  const statusCol = headers.indexOf('status') + 1;
  const dateCol = headers.indexOf('last confirmed') + 1;
  if (!orgCol || !statusCol || !dateCol) {
    throw new Error('The Tracker tab needs Organization, Status and Last confirmed columns in row 1.');
  }

  // Add the "Check every (days)" setting if missing
  const settings = ss.getSheetByName('Settings');
  if (!readSettings_(ss)['Check every (days)']) {
    settings.appendRow(['Check every (days)', 30,
      'Days before an organization shows "Call needed" in the Tracker tab']);
  }

  // Unique organizations from Services, with their first phone number
  const services = ss.getSheetByName('Services').getDataRange().getDisplayValues();
  const sHeaders = services.shift().map(h => h.trim().toLowerCase());
  const sOrg = sHeaders.findIndex(h => h.startsWith('organization'));
  const sPhone = sHeaders.findIndex(h => h.startsWith('phone'));
  const phones = {};
  for (const row of services) {
    const org = row[sOrg].trim();
    if (org && !(org in phones)) phones[org] = sPhone >= 0 ? row[sPhone].trim() : '';
  }

  // Append organizations missing from Tracker
  const existing = tracker.getLastRow() > 1
    ? tracker.getRange(2, orgCol, tracker.getLastRow() - 1, 1).getDisplayValues().map(r => r[0].trim())
    : [];
  for (const org of Object.keys(phones)) {
    if (existing.includes(org)) continue;
    const row = new Array(headers.length).fill('');
    row[orgCol - 1] = asText_(org);
    if (phoneCol) row[phoneCol - 1] = asText_(phones[org]);
    tracker.appendRow(row);
  }

  // Status formula per row, based on Last confirmed and the Settings value
  const lastRow = tracker.getLastRow();
  const days = "IFERROR(VLOOKUP(\"Check every (days)\", Settings!A:B, 2, FALSE), 30)";
  const statusCells = [];
  for (let r = 2; r <= lastRow; r++) {
    const org = tracker.getRange(r, orgCol).getA1Notation();
    const date = tracker.getRange(r, dateCol).getA1Notation();
    statusCells.push(['=IF(' + org + '="", "", ' +
      'IF(OR(' + date + '="", TODAY() - ' + date + ' > ' + days + '), "Call needed", ' +
      'IF(TODAY() - ' + date + ' > ' + days + ' - 7, "Due soon", "Up to date")))']);
  }
  if (statusCells.length) {
    tracker.getRange(2, statusCol, statusCells.length, 1).setFormulas(statusCells);
    tracker.getRange(2, dateCol, statusCells.length, 1).setNumberFormat('mmm d, yyyy');
  }

  // Conditional colors for the three statuses: green, yellow, red
  const statusRange = tracker.getRange(2, statusCol, Math.max(tracker.getMaxRows() - 1, 1), 1);
  const colors = ['#d9ead3', '#fff2cc', '#f4cccc'];
  const rules = tracker.getConditionalFormatRules().filter(rule =>
    !rule.getRanges().some(range => range.getColumn() === statusCol));
  TRACKER_STATUS.forEach((status, i) => {
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo(status).setBackground(colors[i]).setRanges([statusRange]).build());
  });
  tracker.setConditionalFormatRules(rules);

  // Freeze the header and add a filter
  tracker.setFrozenRows(1);
  if (!tracker.getFilter()) tracker.getDataRange().createFilter();
  Logger.log('Tracker is ready: ' + (lastRow - 1) + ' rows.');
}

// Simple trigger. When rows in Services are edited, stamps today's date
// in Tracker "Last confirmed" for the organizations on those rows.
function onEdit(e) {
 try {
  // Ignore calls without a real Range (e.g. from google.script.run)
  if (!e || !e.range || typeof e.range.getSheet !== 'function') return;
  const sheet = e.range.getSheet();
  if (['Services', 'Flyers', 'Settings'].includes(sheet.getName())) {
    clearPageCache_();
  }
  if (sheet.getName() === REQUESTS_TAB) { onRequestEdit_(sheet, e); return; }
  if (sheet.getName() !== 'Services' || e.range.getLastRow() < 2) return;

  const headers = headersOf_(sheet);
  const orgCol = headers.findIndex(h => h.startsWith('organization')) + 1;
  if (!orgCol) return;

  const firstRow = Math.max(e.range.getRow(), 2);
  const orgs = sheet.getRange(firstRow, orgCol, e.range.getLastRow() - firstRow + 1, 1)
    .getDisplayValues().map(r => r[0].trim()).filter(org => org);
  if (orgs.length) markConfirmed_(orgs);
 } catch (err) {
  notifyError_('onEdit', err);
 }
}

// Runs on an edit in the requests tab. Setting a row's Status to Approved
// publishes a New organization request into Services. Other edits do nothing.
function onRequestEdit_(sheet, e) {
  const statusCol = REQUEST_HEADERS.indexOf('Status') + 1;
  if (e.range.getColumn() !== statusCol || e.range.getRow() < 2 || e.range.getNumRows() !== 1) return;
  if (String(e.value || '').trim() !== 'Approved') return;
  approveRequest_(sheet, e.range.getRow());
}

// Reads one approved request row: a New organization request adds rows to Services,
// an Update changes the hours on its one service's row
function approveRequest_(sheet, row) {
  const headers = sheet.getRange(1, 1, 1, REQUEST_HEADERS.length).getDisplayValues()[0];
  const values = sheet.getRange(row, 1, 1, REQUEST_HEADERS.length).getDisplayValues()[0];
  const get = name => { const i = headers.indexOf(name); return i >= 0 ? String(values[i] || '').trim() : ''; };
  const statusCell = sheet.getRange(row, REQUEST_HEADERS.indexOf('Status') + 1);

  if (get('Type') === 'Update') {
    if (/^Updated /.test(String(statusCell.getNote() || ''))) return;
    const org = get('Organization');
    const service = get('Services');
    if (!org) { statusCell.setNote('Could not update: missing organization.'); return; }
    if (!service || service === 'Other' || service.includes(',')) { statusCell.setNote('Could not update hours: pick one service, or make the change in Services by hand.'); return; }
    const days = {};
    DAY_KEYS.forEach(d => { days[d] = get(d); });
    if (!DAY_KEYS.some(d => days[d])) { statusCell.setNote('Could not update: no hours were sent.'); return; }
    const changed = updateServicesRows_(org, service, days);
    const added = changed ? false : addServiceForOrg_(org, service, days);
    clearPageCache_();
    statusCell.setNote(changed ? 'Updated ' + service + ' hours for ' + org + ' on ' + new Date().toDateString() + '.'
      : added ? 'Added ' + service + ' for ' + org + ' on ' + new Date().toDateString() + '. Check the new row in Services.'
      : 'Could not update: ' + org + ' is not in Services.');
    return;
  }
  if (get('Type') !== 'New organization') {
    statusCell.setNote('Request type not recognized: make the change in Services by hand.');
    return;
  }
  if (/^Added /.test(String(statusCell.getNote() || ''))) return;

  const org = get('Organization');
  const services = get('Services').split(',').map(s => s.trim()).filter(s => s && s !== 'Other');
  if (!org || !services.length) { statusCell.setNote('Could not publish: missing organization or service.'); return; }

  const days = {};
  DAY_KEYS.forEach(d => { const v = get(d); if (v) days[d] = v; });
  const added = addServicesRows_(org, services, {
    address: get('Address'), area: get('Town'), phone: get('Phone'),
    days: days, notes: get('Details'), access: get('Walk-in or appointment')
  });
  clearPageCache_();
  statusCell.setNote(added
    ? 'Added ' + added + ' to Services on ' + new Date().toDateString() + '. Check the row and adjust hours per day if they differ.'
    : 'Could not publish: the Services tab is missing.');
}

// Appends one Services row per service, mapping values to columns by header name.
// Returns the service names added, or '' when the Services tab is missing.
function addServicesRows_(org, services, info) {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  if (!sheet) return '';
  const headers = headersOf_(sheet);
  const col = prefix => headers.findIndex(h => h.startsWith(prefix));
  const dayCols = DAY_PREFIXES.map(col);
  const schedule = info.days || {};
  const walk = /walk-in/i.test(info.access) ? '' : 'No';

  services.forEach(service => {
    const rowValues = new Array(headers.length).fill('');
    const put = (prefix, value) => { const c = col(prefix); if (c >= 0) rowValues[c] = asText_(value); };
    put('service', service);
    put('organization', org);
    put('address', info.address);
    put('area', info.area);
    put('phone', info.phone);
    put('notes', info.notes);
    if (col('include') >= 0) rowValues[col('include')] = 'Yes';
    if (col('walk-in') >= 0) rowValues[col('walk-in')] = walk;
    DAY_KEYS.forEach((key, i) => {
      const value = schedule[key];
      if (dayCols[i] >= 0 && value && value !== 'Closed') rowValues[dayCols[i]] = asText_(value);
    });
    sheet.appendRow(rowValues);
  });
  return services.join(', ');
}

// Updates the weekly hours on the Services rows for one organization and service. Each day
// column is set to the submitted hours, or cleared when that day is closed.
// Returns the number of rows changed.
function updateServicesRows_(org, service, days) {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  if (!sheet) return 0;
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) return 0;
  const headers = headersOf_(sheet);
  const col = prefix => headers.findIndex(h => h.startsWith(prefix));
  const orgCol = col('organization');
  const serviceCol = col('service');
  if (orgCol < 0 || serviceCol < 0) return 0;
  const dayCols = DAY_PREFIXES.map(col);
  const grid = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
  const wanted = String(org).trim().toLowerCase();
  const wantedService = String(service).trim().toLowerCase();
  let changed = 0;
  grid.forEach((rowValues, idx) => {
    if (String(rowValues[orgCol] || '').trim().toLowerCase() !== wanted) return;
    if (String(rowValues[serviceCol] || '').trim().toLowerCase() !== wantedService) return;
    DAY_KEYS.forEach((key, i) => {
      const c = dayCols[i];
      if (c < 0) return;
      const value = days[key];
      rowValues[c] = (value && value !== 'Closed') ? asText_(value) : '';
    });
    sheet.getRange(idx + 2, 1, 1, lastCol).setValues([rowValues]);
    changed++;
  });
  return changed;
}

// Adds a Services row for a service an organization doesn't list yet, copying its address,
// town, phone and walk-in from its first row. Returns true when a row was added.
function addServiceForOrg_(org, service, days) {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  if (!sheet || sheet.getLastRow() < 2) return false;
  const headers = headersOf_(sheet);
  const col = prefix => headers.findIndex(h => h.startsWith(prefix));
  const orgCol = col('organization');
  if (orgCol < 0 || col('service') < 0) return false;
  const grid = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
  const wanted = String(org).trim().toLowerCase();
  const first = grid.find(rowValues => String(rowValues[orgCol] || '').trim().toLowerCase() === wanted);
  if (!first) return false;
  const rowValues = headers.map((h, i) => ['address', 'area', 'phone', 'walk-in', 'include'].some(p => h.startsWith(p)) ? first[i] : '');
  rowValues[orgCol] = first[orgCol];
  rowValues[col('service')] = asText_(service);
  DAY_PREFIXES.map(col).forEach((c, i) => {
    const value = days[DAY_KEYS[i]];
    if (c >= 0 && value && value !== 'Closed') rowValues[c] = asText_(value);
  });
  sheet.appendRow(rowValues);
  return true;
}

// Sets Tracker "Last confirmed" to today for the given organization names
function markConfirmed_(orgs) {
  const tracker = SpreadsheetApp.getActive().getSheetByName('Tracker');
  if (!tracker || tracker.getLastRow() < 2) return;
  const headers = headersOf_(tracker);
  const orgCol = headers.indexOf('organization') + 1;
  const dateCol = headers.indexOf('last confirmed') + 1;
  if (!orgCol || !dateCol) return;

  const count = tracker.getLastRow() - 1;
  const names = tracker.getRange(2, orgCol, count, 1).getDisplayValues();
  const dates = tracker.getRange(2, dateCol, count, 1).getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  let changed = false;
  names.forEach((name, i) => {
    if (orgs.includes(name[0].trim())) { dates[i][0] = today; changed = true; }
  });
  if (changed) tracker.getRange(2, dateCol, count, 1).setValues(dates); // one write
}

// Row 1 of a sheet, trimmed and lowercase
function headersOf_(sheet) {
  return sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
    .map(h => h.trim().toLowerCase());
}

// Clears the cached page data so visitors see the change right away
function clearPageCache_() {
  try { CacheService.getScriptCache().remove(PAGE_CACHE_KEY); } catch (err) { /* cache expires on its own */ }
}

// ---------------------------------------------------------------------------
// Walk-in? column: marks referral-only places so they stay off the walk-in
// schedule. The weekly schedule lists walk-in places only.
// ---------------------------------------------------------------------------

function setupWalkIns() {
  ownerOnly_();
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  const headers = headersOf_(sheet);

  // Walk-in? column: add if missing, set No where notes mention a referral
  let walkCol = headers.findIndex(h => h.startsWith('walk-in')) + 1;
  if (!walkCol) {
    walkCol = headers.length + 1;
    sheet.getRange(1, walkCol).setValue('Walk-in?').setFontWeight('bold');
    headers.push('walk-in?');
  }
  const notesCol = headers.findIndex(h => h.startsWith('notes')) + 1;
  const orgCol = headers.findIndex(h => h.startsWith('organization')) + 1;
  const lastRow = sheet.getLastRow();
  if (notesCol && lastRow > 1) {
    const notes = sheet.getRange(2, notesCol, lastRow - 1, 1).getDisplayValues();
    const walk = sheet.getRange(2, walkCol, lastRow - 1, 1).getDisplayValues();
    const orgs = sheet.getRange(2, orgCol, lastRow - 1, 1).getDisplayValues();
    const column = []; // the whole Walk-in? column, rebuilt once and written in a single setValues
    let changed = false;
    notes.forEach((note, i) => {
      if (walk[i][0].trim()) { column.push([walk[i][0]]); return; } // keep existing values
      if (/no walk-?ins?|coordinated entry referral/i.test(note[0])) {
        column.push(['No']);
        changed = true;
        Logger.log('Walk-in? set to No: ' + orgs[i][0]);
      } else {
        column.push(['']);
      }
    });
    if (changed) sheet.getRange(2, walkCol, column.length, 1).setValues(column); // one write, not one per row
  }

  Logger.log('Walk-in? column is set. Referral-only places will stay off the walk-in schedule.');
}

// ---------------------------------------------------------------------------
// Who it serves column: groups a place is for, shown as tags on the page.
// ---------------------------------------------------------------------------

const WHO_CHOICES = ['Everyone', 'Adults 18 and older', 'Men', 'Women', 'Families with children', 'Youth 12 to 17', 'Veterans', 'Only through 211'];

// Fills empty cells from the notes and organization name
const WHO_FROM_NOTES = [
  { group: 'Adults 18 and older', test: /18\+|single adults|\badults\b/i },
  { group: 'Men', test: /\bmen only\b|\bmen 18|\(men\b/i },
  { group: 'Women', test: /\bwomen\b|pregnant/i },
  { group: 'Families with children', test: /families with children/i },
  { group: 'Youth 12 to 17', test: /ages 12|boys and girls/i },
  { group: 'Veterans', test: /veteran/i },
  { group: 'Only through 211', test: /through 211|turning point/i }
];

function setupWhoItServes() {
  ownerOnly_();
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  let headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0]
    .map(h => h.trim().toLowerCase());

  // Who it serves column: add if missing
  let whoCol = headers.findIndex(h => h.startsWith('who')) + 1;
  if (!whoCol) {
    whoCol = headers.length + 1;
    sheet.getRange(1, whoCol).setValue('Who it serves').setFontWeight('bold');
    headers.push('who it serves');
  }

  // Dropdown on the whole column; two groups can be typed with a comma
  const rows = Math.max(sheet.getMaxRows() - 1, 1);
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(WHO_CHOICES, true)
    .setAllowInvalid(true)
    .setHelpText('Pick who this place is for. For two groups, type them with a comma, like: Men, Veterans')
    .build();
  sheet.getRange(2, whoCol, rows, 1).setDataValidation(rule);

  // Empty cells: suggested groups from notes and name, existing values kept
  const notesCol = headers.findIndex(h => h.startsWith('notes')) + 1;
  const orgCol = headers.findIndex(h => h.startsWith('organization')) + 1;
  const lastRow = sheet.getLastRow();
  if (notesCol && orgCol && lastRow > 1) {
    const notes = sheet.getRange(2, notesCol, lastRow - 1, 1).getDisplayValues();
    const orgs = sheet.getRange(2, orgCol, lastRow - 1, 1).getDisplayValues();
    const who = sheet.getRange(2, whoCol, lastRow - 1, 1).getDisplayValues();
    const column = [];
    let changed = false;
    notes.forEach((note, i) => {
      if (who[i][0].trim()) { column.push([who[i][0]]); return; }
      const text = orgs[i][0] + '. ' + note[0];
      const found = WHO_FROM_NOTES.filter(g => g.test.test(text)).map(g => g.group);
      const groups = /domestic violence/i.test(text) ? found.filter(g => g === 'Only through 211')
        : /\bmen and women/i.test(text) ? ['Adults 18 and older'].concat(found.filter(g => g === 'Only through 211'))
        : found;
      column.push([groups.join(', ')]);
      if (groups.length) {
        changed = true;
        Logger.log('Who it serves set to ' + groups.join(', ') + ': ' + orgs[i][0]);
      }
    });
    if (changed) sheet.getRange(2, whoCol, column.length, 1).setValues(column);
  }

  Logger.log('Who it serves column is set. Check the suggested groups, blank means open to everyone.');
}

// Visitor function. Returns everything the page displays (published data only:
// Services, Flyers and Media folder; never Tracker, Settings or requests).
// Cached for PAGE_CACHE_SECONDS to keep Drive and Sheets calls low.
function getPageData() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(PAGE_CACHE_KEY);
  if (hit) return JSON.parse(hit);

  let data;
  try {
    data = buildPageData_();
  } catch (err) {
    notifyError_('getPageData', err); // tell the owner the public page failed to build
    throw err;
  }
  const json = JSON.stringify(data);
  if (Utilities.newBlob(json).getBytes().length < 100000) cache.put(PAGE_CACHE_KEY, json, PAGE_CACHE_SECONDS);
  return data;
}

function buildPageData_() {
  const ss = SpreadsheetApp.getActive();
  const settings = readSettings_(ss);

  let lastUpdated = settings['Last published'];
  if (!lastUpdated) {
    const changed = DriveApp.getFileById(ss.getId()).getLastUpdated();
    lastUpdated = Utilities.formatDate(changed, ss.getSpreadsheetTimeZone(), 'MMM d, yyyy');
  }

  // The flyer titled "...Resource Guide..." is returned separately (own button)
  const flyers = readFlyers_(ss);
  const guide = flyers.find(flyer => /resource guide/i.test(flyer.title)) || null;
  const lists = readServices_(ss, settings['Service order']);

  return {
    updated: lastUpdated,
    services: lists.services,
    guide: guide,
    flyers: flyers.filter(flyer => flyer !== guide),
    events: readMedia_(settings['Media folder'])
  };
}

// Visitor function. Returns one flyer as base64. Only IDs the page lists
// (Flyers rows not hidden, Media folder files) are served; anything else in
// the owner's Drive is refused.
function getFlyerFile(fileId) {
  if (typeof fileId !== 'string' || !/^[\w-]{20,100}$/.test(fileId)) throw new Error('not listed');
  const data = getPageData();
  const listed = [data.guide].concat(data.flyers, data.events)
    .some(flyer => flyer && flyer.id === fileId);
  if (!listed) throw new Error('not listed');

  const file = DriveApp.getFileById(fileId);
  const type = file.getMimeType();
  if (!isFlyerType_(type)) throw new Error('wrong type');
  const blob = FLYER_TYPES.includes(type) ? file.getBlob() : file.getAs(MimeType.PDF);

  const bytes = blob.getBytes();
  if (bytes.length > MAX_FILE_SIZE) throw new Error('too big');

  return {
    type: blob.getContentType(),
    name: file.getName(),
    data: Utilities.base64Encode(bytes)
  };
}

// ---------------------------------------------------------------------------
// Requests sheet: update / new organization requests sent from the page form
// ---------------------------------------------------------------------------
const REQUESTS_TAB = 'Update/New Organization Requests';
const ACCESS_TYPES = ['Walk-in', 'Appointment', 'Walk-in and appointment'];
const DAY_KEYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
const DAY_PREFIXES = DAY_KEYS.map(d => d.toLowerCase()); // Services sheet day column prefixes
const REQUEST_STATUSES = ['Pending', 'Approved', 'Rejected'];

// Creates the requests tab and checks the REQUEST_EMAIL script property.
// Running it also prompts for the mail permission submitRequest() needs.
function setupRequests() {
  ownerOnly_();
  if (!requestEmail_()) {
    throw new Error('Add the script property REQUEST_EMAIL first: Project Settings > Script properties.');
  }
  requestsSheet_();
  Logger.log(REQUESTS_TAB + ' tab is ready. Emails left today: ' + MailApp.getRemainingDailyQuota());
}

// Address that receives requests, from Script Properties
function requestEmail_() {
  const email = String(PropertiesService.getScriptProperties().getProperty('REQUEST_EMAIL') || '').trim();
  return isEmail_(email) ? email : '';
}

// Emails the owner (REQUEST_EMAIL) when something fails. Deduplicates the same
// error for an hour and caps the number per day, so a repeating fault cannot
// flood the inbox or burn the Gmail sending quota. Never throws.
function notifyError_(where, err) {
  try {
    const to = requestEmail_();
    if (!to || MailApp.getRemainingDailyQuota() <= 0) return;

    const message = String(err && err.message ? err.message : err);
    const detail = err && err.stack ? err.stack : message;
    const cache = CacheService.getScriptCache();
    const key = 'err-' + where + '-' + message.slice(0, 80); // one notice per error per function per hour
    if (cache.get(key)) return; // same error already reported in the last hour

    const dayCount = readDayCount_('ERRORS_TODAY');
    if (dayCount >= MAX_ERROR_EMAILS_PER_DAY) return;

    MailApp.sendEmail({
      to: to,
      subject: 'Valley Connect: a problem in ' + where,
      body: 'Valley Connect hit an error and may need a look.\n\n' +
        'Where: ' + where + '\n' +
        'When: ' + new Date() + '\n\n' +
        'Details:\n' + detail + '\n\n' +
        'This is an automatic notice. If the app is working now, no action may be needed.',
      name: 'Valley Connect'
    });
    cache.put(key, '1', 3600);
    saveDayCount_('ERRORS_TODAY', dayCount + 1);
  } catch (e) {
    // Error reporting must never break the thing it reports on.
  }
}

// Visitor function. Validates the form, saves it, then emails REQUEST_EMAIL.
// Update: { kind: 'update', org, services: [names], address, town, phone, schedule, details, name, email }
// New:    { kind: 'new', org, services: [names], access, address, town, days: [keys], hours, details, name, email }
// Every field is required. Throws 'invalid' or 'busy'; the page shows its own text.
function submitRequest(form) {
  if (!form || typeof form !== 'object' || Array.isArray(form)) throw new Error('invalid');
  const kind = form.kind === 'update' ? 'Update' : form.kind === 'new' ? 'New organization' : '';
  const org = cleanInput_(form.org, 150);
  const details = cleanInput_(form.details, 2000);
  const name = cleanInput_(form.name, 100);
  const email = cleanInput_(form.email, 254);
  if (!kind || org.length < 2 || details.length < 3 || name.length < 2 || !isEmail_(email)) throw new Error('invalid');

  // Allowed values come from the published data, not from the browser
  const data = getPageData();
  let services = [];
  let access = '';
  let address = '';
  let town = '';
  let phone = '';
  let sched = {};
  if (kind === 'Update') {
    const known = data.services.flatMap(service => service.rows)
      .map(place => String(place.org || '').trim());
    if (!known.includes(org)) throw new Error('invalid');
    // Optional: the services the sender wants listed; recorded for the owner to apply by hand
    if (form.services != null) services = checkServices_(form.services, data);
    // Optional: the address, town and phone the sender wants on file; recorded for the owner to apply by hand
    if (form.address != null) address = cleanInput_(form.address, 200);
    if (form.town != null) town = cleanInput_(form.town, 60);
    if (form.phone != null) {
      phone = cleanInput_(form.phone, 30);
      if (phone && (phone.match(/\d/g) || []).length < 7) throw new Error('invalid');
    }
    sched = parseSchedule_(form.schedule); // the edited weekly hours, applied only when the owner approves
  } else {
    services = checkServices_(form.services, data);
    if (!services.length) throw new Error('invalid');
    access = ACCESS_TYPES.includes(form.access) ? form.access : '';
    if (!access) throw new Error('invalid');
    address = cleanInput_(form.address, 200);
    town = cleanInput_(form.town, 60);
    phone = cleanInput_(form.phone, 30);
    sched = parseSchedule_(form.schedule);
    const openDays = DAY_KEYS.filter(d => sched[d] && sched[d] !== 'Closed').length;
    if (address.length < 3 || town.length < 2 || !openDays) throw new Error('invalid');
  }
  const dayCells = DAY_KEYS.map(d => asText_(sched[d] || ''));

  const to = requestEmail_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('busy');
  let row;
  let emailing;
  try {
    countRequest_(); // throws 'busy' over the hourly or daily cap
    emailing = Boolean(to) && MailApp.getRemainingDailyQuota() > 0;
    const sheet = requestsSheet_();
    sheet.appendRow([new Date(), kind, asText_(org), asText_(services.join(', ')), access,
      asText_(address), asText_(town), asText_(phone), ...dayCells,
      asText_(details), asText_(name), asText_(email), 'Pending']);
    row = sheet.getLastRow();
    if (!emailing) sheet.getRange(row, REQUEST_HEADERS.length).setNote('Not emailed: no address set or daily quota reached.');
  } finally {
    lock.releaseLock();
  }

  if (emailing) {
    let body = 'Sent from the public Valley Connect form. Check it before acting on it, ' +
      'and do not open links in it.\n\n' +
      'Request: ' + kind + '\n' + 'Organization: ' + org + '\n';
    if (kind === 'New organization') {
      const schedLines = DAY_KEYS.filter(d => sched[d]).map(d => '  ' + d + ': ' + sched[d]).join('\n');
      body += 'Services: ' + services.join(', ') + '\n' + 'Walk-in or appointment: ' + access + '\n' +
        'Address: ' + address + '\n' + 'Town: ' + town + '\n' +
        'Phone: ' + phone + '\n' +
        'Hours of service:\n' + schedLines + '\n';
    }
    if (kind === 'Update') {
      if (services.length) body += 'Requested services (set these in the sheet by hand): ' + services.join(', ') + '\n';
      if (address) body += 'Requested address (set this in the sheet by hand): ' + address + '\n';
      if (town) body += 'Requested town (set this in the sheet by hand): ' + town + '\n';
      if (phone) body += 'Requested phone (set this in the sheet by hand): ' + phone + '\n';
      if (DAY_KEYS.some(d => sched[d])) {
        const schedLines = DAY_KEYS.map(d => '  ' + d + ': ' + (sched[d] || 'Closed')).join('\n');
        body += 'Requested hours of service (applied when you approve):\n' + schedLines + '\n';
      }
    }
    body += '\n' + details + '\n\n' + 'Name: ' + name + '\n' + 'Email: ' + email + '\n\n' +
      'Saved in the ' + REQUESTS_TAB + ' tab, row ' + row + '. Set its Status to Approved to publish it.';
    try {
      MailApp.sendEmail({ to: to, subject: 'Valley Connect: ' + kind + ' - ' + org, body: body, name: 'Valley Connect' });
    } catch (err) {
      // The request is saved either way; mark the row so it is not missed
      requestsSheet_().getRange(row, REQUEST_HEADERS.length).setNote('Email failed. The request is saved.');
      notifyError_('submitRequest email', err); // a request came in but the email did not send
    }
  }
  return { ok: true };
}

// Services picked on the form, each one a service on the page or Other; throws 'invalid' otherwise
function checkServices_(picked, data) {
  const allowed = data.services.map(service => service.name).concat('Other');
  if (!Array.isArray(picked) || picked.length > allowed.length) throw new Error('invalid');
  const services = [...new Set(picked)];
  if (!services.every(name => allowed.includes(name))) throw new Error('invalid');
  return services;
}

// Counts one request against the hourly (cache) and daily (properties) caps.
// Call only while holding the script lock.
function countRequest_() {
  const cache = CacheService.getScriptCache();
  const hourKey = 'requests-' + Math.floor(Date.now() / 3600000);
  const hourCount = Number(cache.get(hourKey) || 0);

  const dayCount = readDayCount_('REQUESTS_TODAY');

  if (hourCount >= MAX_REQUESTS_PER_HOUR || dayCount >= MAX_REQUESTS_PER_DAY) throw new Error('busy');
  cache.put(hourKey, String(hourCount + 1), 3600);
  saveDayCount_('REQUESTS_TODAY', dayCount + 1);
}

// Today's count stored in a script property as "yyyy-MM-dd|count"; 0 on a new day
function readDayCount_(name) {
  const saved = String(PropertiesService.getScriptProperties().getProperty(name) || '').split('|');
  return saved[0] === todayKey_() ? Number(saved[1] || 0) : 0;
}

function saveDayCount_(name, count) {
  PropertiesService.getScriptProperties().setProperty(name, todayKey_() + '|' + count);
}

function todayKey_() {
  return Utilities.formatDate(new Date(), 'America/New_York', 'yyyy-MM-dd');
}

const REQUEST_HEADERS = ['Received', 'Type', 'Organization', 'Services', 'Walk-in or appointment',
  'Address', 'Town', 'Phone', ...DAY_KEYS,
  'Details', 'Name', 'Email', 'Status'];

// Returns the requests tab, creating it if needed. A tab made by the earlier
// version (single Contact column) gets the new header row when it has no requests yet.
function requestsSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(REQUESTS_TAB);
  if (!sheet) {
    sheet = ss.insertSheet(REQUESTS_TAB);
    sheet.setFrozenRows(1);
  }
  const header = sheet.getRange(1, 1, 1, REQUEST_HEADERS.length);
  if (sheet.getLastRow() <= 1 && header.getDisplayValues()[0].join('|') !== REQUEST_HEADERS.join('|')) {
    header.setValues([REQUEST_HEADERS]).setFontWeight('bold');
  }
  setStatusValidation_(sheet);
  return sheet;
}

// Puts a Pending / Approved / Rejected dropdown on the whole Status column
function setStatusValidation_(sheet) {
  const statusCol = REQUEST_HEADERS.indexOf('Status') + 1;
  const rows = Math.max(sheet.getMaxRows() - 1, 1);
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(REQUEST_STATUSES, true).build();
  sheet.getRange(2, statusCol, rows, 1).setDataValidation(rule);
}

// ---------------------------------------------------------------------------
// Sheet protection (owner-only edits on private tabs, warnings on headers)
// ---------------------------------------------------------------------------

function setupProtection() {
  ownerOnly_();
  const ss = SpreadsheetApp.getActive();
  requestsSheet_();

  // Whole tabs only the owner can edit
  [REQUESTS_TAB, 'Tracker', 'Settings'].forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) return;
    const protection = sheet.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0] || sheet.protect();
    protection.setDescription('Owner only');
    protection.removeEditors(protection.getEditors());
    if (protection.canDomainEdit()) protection.setDomainEdit(false);
  });

  // Header rows: warn before editing (renaming a header breaks the page)
  ['Services', 'Flyers'].forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet) return;
    const header = sheet.getRange(1, 1, 1, sheet.getMaxColumns());
    const exists = sheet.getProtections(SpreadsheetApp.ProtectionType.RANGE)
      .some(p => p.getRange().getA1Notation() === header.getA1Notation());
    if (!exists) header.protect().setDescription('Header row: the page reads these names').setWarningOnly(true);
  });
  Logger.log('Protection is set.');
}

// ---------------------------------------------------------------------------
// Daily backup: copies every tab (values only) into a separate private
// spreadsheet, "Valley Connect backups", and keeps the last BACKUP_KEEP days.
// ---------------------------------------------------------------------------
const BACKUP_KEEP = 14;

function setupBackup() {
  ownerOnly_();
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('BACKUP_SPREADSHEET_ID');
  try {
    if (id) SpreadsheetApp.openById(id);
  } catch (err) {
    id = ''; // deleted or not accessible: make a new one
  }
  if (!id) {
    id = SpreadsheetApp.create('Valley Connect backups').getId();
    props.setProperty('BACKUP_SPREADSHEET_ID', id);
  }

  // One daily trigger, around 3 AM. Removes any old weekly or daily trigger first.
  ScriptApp.getProjectTriggers()
    .filter(trigger => ['weeklyBackup', 'dailyBackup'].includes(trigger.getHandlerFunction()))
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(3).create();

  backupNow_();
  Logger.log('Backup made. Daily backups are on.');
}

// Time trigger handler. Ignores calls that are not from this project's own trigger.
function dailyBackup(e) {
  const uid = e && typeof e.triggerUid === 'string' ? e.triggerUid : '';
  if (!uid || !ScriptApp.getProjectTriggers().some(trigger => trigger.getUniqueId() === uid)) return;
  try {
    backupNow_();
  } catch (err) {
    notifyError_('dailyBackup', err); // a backup failed; tell the owner so it is not missed
  }
}

function backupNow_() {
  const id = PropertiesService.getScriptProperties().getProperty('BACKUP_SPREADSHEET_ID');
  if (!id) return;
  const ss = SpreadsheetApp.getActive();
  const backup = SpreadsheetApp.openById(id);
  const stamp = Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd HHmm');

  ss.getSheets().forEach(sheet => {
    const copy = sheet.copyTo(backup).setName((stamp + ' ' + sheet.getName()).slice(0, 99));
    const range = sheet.getDataRange();
    copy.getRange(1, 1, range.getNumRows(), range.getNumColumns()).setValues(range.getValues()); // formulas -> values
  });

  // Keep the newest BACKUP_KEEP backup dates; remove other tabs (like "Sheet1")
  const isBackupTab = name => /^\d{4}-\d{2}-\d{2} \d{4} /.test(name);
  const dates = [...new Set(backup.getSheets().map(s => s.getName()).filter(isBackupTab).map(n => n.slice(0, 10)))]
    .sort().reverse().slice(0, BACKUP_KEEP);
  backup.getSheets().forEach(sheet => {
    const name = sheet.getName();
    if (!(isBackupTab(name) && dates.includes(name.slice(0, 10)))) backup.deleteSheet(sheet);
  });
}

// Strings only (anything else becomes ''), control characters removed, trimmed,
// cut to max length; short fields become one line
function cleanInput_(value, max) {
  if (typeof value !== 'string') return '';
  let text = value.replace(/[\u0000-\u0008\u000B-\u001F\u007F]/g, '').trim();
  if (max <= 150) text = text.replace(/\s+/g, ' ');
  return text.slice(0, max);
}

// Plain email address check (also used for REQUEST_EMAIL)
function isEmail_(text) {
  return typeof text === 'string' && text.length <= 254 && /^[^\s@<>,;"]+@[^\s@<>,;"]+\.[a-z]{2,}$/i.test(text);
}

// Stops the sheet from reading user text as a formula
function asText_(text) {
  return /^[=+\-@]/.test(text) ? "'" + text : text;
}

// Cleans the per day schedule from the browser into { Mon: '9 AM-5 PM', Tue: 'Closed', ... }
function parseSchedule_(raw) {
  const out = {};
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return out;
  DAY_KEYS.forEach(day => {
    const value = cleanInput_(raw[day], 40);
    if (value === 'Closed') { out[day] = 'Closed'; return; }
    if (value.length >= 3) out[day] = value;
  });
  return out;
}

// Settings sheet as { name: value } (column A = name, column B = value)
function readSettings_(ss) {
  const settings = {};
  const sheet = ss.getSheetByName('Settings');
  if (!sheet) return settings;

  for (const [name, value] of sheet.getDataRange().getDisplayValues()) {
    if (name) settings[name.trim()] = String(value).trim();
  }
  return settings;
}

// Services sheet: one row per service per place.
// Returns schedule services grouped and ordered by Settings "Service order".
function readServices_(ss, serviceOrder) {
  const empty = { services: [] };
  const sheet = ss.getSheetByName('Services');
  if (!sheet) return empty;

  const rows = sheet.getDataRange().getDisplayValues();
  const headers = rows.shift().map(h => h.trim().toLowerCase());
  const col = name => headers.findIndex(h => h.startsWith(name));
  const dayCols = DAY_PREFIXES.map(col);

  // Walk-in? = No               -> skipped (referral-only places), unless Who it serves has 211
  // Service starting with "211"  -> skipped (211 sign-up is no longer shown)
  // Everything else              -> weekly schedule
  const byService = {};
  for (const row of rows) {
    const service = row[col('service')].trim();
    if (!service) continue;
    if (col('include') >= 0 && !isYes_(row[col('include')])) continue;
    if (/^211/.test(service)) continue;
    const who = col('who') >= 0 ? row[col('who')] : '';
    if (col('walk-in') >= 0 && isNo_(row[col('walk-in')]) && !/211/.test(who)) continue;

    const place = {
      org: row[col('organization')],
      address: row[col('address')],
      area: col('area') >= 0 ? row[col('area')] : '',
      region: col('region') >= 0 ? row[col('region')] : '', // optional: groups towns (blank = Lehigh Valley)
      phone: row[col('phone')],
      days: dayCols.map(c => (c >= 0 ? row[c].trim() : '')),
      notes: col('notes') >= 0 ? row[col('notes')] : '',
      who: who,                                               // optional column: Who it serves
      about: col('about') >= 0 ? row[col('about')] : '',      // optional column
      website: col('website') >= 0 ? row[col('website')] : '' // optional column
    };

    if (!byService[service]) byService[service] = [];
    byService[service].push(place);
  }

  // Services named in Settings first, then the rest in sheet order
  const order = String(serviceOrder || '').split(',').map(s => s.trim()).filter(s => byService[s]);
  for (const service of Object.keys(byService)) {
    if (!order.includes(service)) order.push(service);
  }
  return {
    services: order.map(service => ({ name: service, rows: byService[service] }))
  };
}

// Flyers sheet columns: title, Spanish title, Drive link, Show?
// Blank title falls back to the file name; Show? = No hides the row.
function readFlyers_(ss) {
  const sheet = ss.getSheetByName('Flyers');
  if (!sheet) return [];

  const rows = sheet.getDataRange().getDisplayValues().slice(1);
  const flyers = [];
  for (const [title, spanishTitle, link, show] of rows) {
    const id = getFileId_(link);
    if (!id || isNo_(show)) continue;

    let name = String(title || '').trim();
    if (!name) {
      try {
        name = fileTitle_(DriveApp.getFileById(id));
      } catch (e) {
        continue; // bad link or deleted file
      }
    }
    flyers.push({ id: id, title: name, titleEs: String(spanishTitle || '').trim() || name });
  }
  return flyers;
}

// File name without its extension ("Toy Drive.pdf" -> "Toy Drive")
function fileTitle_(file) {
  return file.getName().replace(/\.[a-z0-9]{2,4}$/i, '');
}

// Media folder: PDFs, images, Docs and Slides, newest first, up to MAX_EVENTS.
function readMedia_(folderLink) {
  const folderId = getFileId_(folderLink);
  if (!folderId) return [];

  let folder;
  try {
    folder = DriveApp.getFolderById(folderId);
  } catch (e) {
    return []; // bad link or deleted folder
  }

  const files = [];
  const list = folder.getFiles();
  while (list.hasNext()) {
    const file = list.next();
    if (isFlyerType_(file.getMimeType()) && !file.isTrashed()) files.push(file);
  }

  files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  return files.slice(0, MAX_EVENTS).map(file => {
    const title = fileTitle_(file);
    return { id: file.getId(), title: title, titleEs: title };
  });
}

// PDFs and pictures as they are, Google Docs and Slides as PDF
function isFlyerType_(type) {
  return FLYER_TYPES.includes(type) || type === MimeType.GOOGLE_DOCS || type === MimeType.GOOGLE_SLIDES;
}

// Extracts a Drive file or folder ID from a URL (or returns a bare ID)
function getFileId_(link) {
  link = String(link || '').trim();
  const match = link.match(/\/d\/([\w-]{20,})/) || link.match(/\/folders\/([\w-]{20,})/) ||
    link.match(/[?&]id=([\w-]{20,})/);
  if (match) return match[1];
  return /^[\w-]{20,}$/.test(link) ? link : '';
}

function isNo_(value) {
  const v = String(value || '').trim().toLowerCase();
  return v === 'no' || v === 'n';
}

function isYes_(value) {
  const v = String(value || '').trim().toLowerCase();
  return v === 'yes' || v === 'y' || v === 'si' || v === 'sí';
}
