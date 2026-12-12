// Valley Connect web app: serves Page.html and the data from this spreadsheet.
// Visitor functions (anyone can call): getPageData, getFlyerFile, submitRequest. Every other public function is owner only or a trigger.
// The request email address is in Script Properties (REQUEST_EMAIL).

const MAX_FILE_SIZE = 20 * 1024 * 1024; // 20 MB
const MAX_EVENTS = 12; // max event flyers returned from the Media folder, newest first
const MAX_REQUESTS_PER_HOUR = 20; // public form cap per hour
const MAX_REQUESTS_PER_DAY = 50;  // public form cap per day
const MAX_REQUESTS_PER_EMAIL = 5; // cap per email address every 6 hours
const PAGE_CACHE_KEY = 'page-data';
const PAGE_CACHE_SECONDS = 300;   // page data cache, 5 minutes
const FLYER_TYPES = ['application/pdf', 'image/png', 'image/jpeg', 'image/gif', 'image/webp']; // no SVG
const MAX_ERROR_EMAILS_PER_DAY = 10; // cap on error emails per day

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Page')
    .setTitle('Valley Connect')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT); // no framing by other sites
}

// Throws unless the owner is running the function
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

// Adds the Media folder row to Settings; paste the Drive folder link in column B
function setupMediaFolder() {
  ownerOnly_();
  const ss = SpreadsheetApp.getActive();
  const link = readSettings_(ss)['Media folder'];
  if (getFileId_(link)) {
    DriveApp.getFolderById(getFileId_(link)); // throws if the link is wrong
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
// Tracker sheet (never sent to the page)
// One row per organization; Status comes from Last confirmed and Settings Check every (days)
// ---------------------------------------------------------------------------

const TRACKER_STATUS = ['Up to date', 'Due soon', 'Call needed'];

// Adds missing organizations to Tracker and rewrites the Status formulas and colors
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

// Stamps Tracker Last confirmed for organizations whose Services rows are edited
function onEdit(e) {
 try {
  // Ignores calls without a real range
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

// Publishes each edited request row whose Status is Approved; writes a note on the row if it fails
function onRequestEdit_(sheet, e) {
  const statusCol = REQUEST_HEADERS.indexOf('Status') + 1;
  if (statusCol < e.range.getColumn() || statusCol > e.range.getLastColumn()) return;
  const firstRow = Math.max(e.range.getRow(), 2);
  const lastRow = e.range.getLastRow();
  if (lastRow < firstRow) return;
  const cells = sheet.getRange(firstRow, statusCol, lastRow - firstRow + 1, 1);
  const statuses = cells.getDisplayValues();
  statuses.forEach((status, i) => {
    if (String(status[0]).trim().toLowerCase() !== 'approved') return;
    const row = firstRow + i;
    const cell = sheet.getRange(row, statusCol);
    try {
      if (status[0] !== 'Approved') cell.setValue('Approved');
      approveRequest_(sheet, row);
    } catch (err) {
      cell.setNote('Could not finish (' + (err && err.message ? err.message : err) + '). Check Services, then set Status to Approved again.');
      notifyError_('approval', err);
    }
  });
}

// Applies one approved request: New adds Services rows, Update sets one service's hours and the address, town and phone
function approveRequest_(sheet, row) {
  const headers = sheet.getRange(1, 1, 1, REQUEST_HEADERS.length).getDisplayValues()[0];
  const values = sheet.getRange(row, 1, 1, REQUEST_HEADERS.length).getDisplayValues()[0];
  const get = name => { const i = headers.indexOf(name); return i >= 0 ? String(values[i] || '').trim() : ''; };
  const statusCell = sheet.getRange(row, REQUEST_HEADERS.indexOf('Status') + 1);

  if (get('Type') === 'Update') {
    if (/^(Updated|Added) /.test(String(statusCell.getNote() || ''))) return;
    const org = get('Organization');
    const service = get('Services');
    if (!org) { statusCell.setNote('Could not update: missing organization.'); return; }
    const days = {};
    DAY_KEYS.forEach(d => { const v = get(d); if (v) days[d] = v; });
    const contact = { address: get('Address'), area: get('Town'), phone: get('Phone') };
    const hasHours = Object.keys(days).length > 0;
    const hasContact = Boolean(contact.address || contact.area || contact.phone);
    if (!hasHours && !hasContact) { statusCell.setNote('Could not update: no changes were sent.'); return; }
    if (!orgListed_(org)) { statusCell.setNote('Could not update: ' + org + ' is not in Services.'); return; }
    const oneService = service && service !== 'Other' && !service.includes(',');
    const contactResult = hasContact ? updateContact_(org, contact) : { changed: [], mixed: [] };
    const changed = contactResult.changed;
    const result = hasHours && oneService ? updateServicesRows_(org, service, days) : '';
    clearPageCache_();
    const date = new Date().toDateString();
    const done = [];
    if (result === 'updated') done.push(service + ' hours');
    if (changed.length) done.push(changed.join(', '));
    let note = result === 'added' ? 'Added ' + service + ' for ' + org + ' on ' + date + '. Check the new row in Services.'
        + (changed.length ? ' Also updated ' + changed.join(', ') + '.' : '')
      : done.length ? 'Updated ' + done.join(' and ') + ' for ' + org + ' on ' + date + '.'
      : contactResult.mixed.length || (hasHours && !oneService) ? 'Nothing applied.'
      : 'No changes needed: Services already matches this request.';
    if (hasHours && !oneService) note += ' Hours not applied: pick one service, or make the change in Services by hand.';
    if (contactResult.mixed.length) note += ' Not applied: ' + contactResult.mixed.join(', ') + ' (' + org + ' has more than one in Services), set it by hand.';
    statusCell.setNote(note);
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

  if (orgListed_(org) && !sameRequestAdded_(sheet, row)) {
    statusCell.setNote('Not added: ' + org + ' is already in Services. Send it as an Update, or add the service in Services by hand.');
    return;
  }
  const days = {};
  DAY_KEYS.forEach(d => { const v = get(d); if (v) days[d] = v; });
  const hidden = !get('Address') || !get('Town');
  const added = addServicesRows_(org, services, {
    address: get('Address'), area: get('Town'), phone: get('Phone'),
    days: days, access: get('Walk-in or appointment'), hidden: hidden
  });
  clearPageCache_();
  statusCell.setNote(!added ? 'Could not publish: the Services tab is missing.'
    : hidden ? 'Added ' + added + ' to Services on ' + new Date().toDateString() + ' as hidden (Include No): add the address and town, then set Include to Yes. Additional information is not copied to Notes.'
    : 'Added ' + added + ' to Services on ' + new Date().toDateString() + '. Check the row and adjust hours per day if they differ. Additional information is not copied to Notes.');
}

// True when another service row of the same new organization request was already added
function sameRequestAdded_(sheet, row) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return false;
  const headers = sheet.getRange(1, 1, 1, REQUEST_HEADERS.length).getDisplayValues()[0];
  const grid = sheet.getRange(2, 1, lastRow - 1, REQUEST_HEADERS.length).getDisplayValues();
  const notes = sheet.getRange(2, REQUEST_HEADERS.indexOf('Status') + 1, lastRow - 1, 1).getNotes();
  const at = name => headers.indexOf(name);
  const key = values => [values[at('Received')], values[at('Type')], String(values[at('Organization')] || '').trim().toLowerCase()].join('|');
  const mine = key(grid[row - 2]);
  return grid.some((values, i) => i !== row - 2 && key(values) === mine && /^Added /.test(String(notes[i][0] || '')));
}

// True when an organization name is already in Services
function orgListed_(org) {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  if (!sheet || sheet.getLastRow() < 2) return false;
  const orgCol = headersOf_(sheet).findIndex(h => h.startsWith('organization'));
  if (orgCol < 0) return false;
  const wanted = String(org).trim().toLowerCase();
  return sheet.getRange(2, orgCol + 1, sheet.getLastRow() - 1, 1).getDisplayValues()
    .some(row => String(row[0]).trim().toLowerCase() === wanted);
}

// Adds one Services row per service; returns the names added
function addServicesRows_(org, services, info) {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  if (!sheet) return '';
  const headers = headersOf_(sheet);
  const col = prefix => headers.findIndex(h => h.startsWith(prefix));
  const dayCols = DAY_PREFIXES.map(col);
  const schedule = info.days || {};
  const walk = !info.access || /walk-in/i.test(info.access) ? '' : /211/.test(info.access) ? 'No' : 'Appointment';

  services.forEach(service => {
    const rowValues = new Array(headers.length).fill('');
    const put = (prefix, value) => { const c = col(prefix); if (c >= 0) rowValues[c] = asText_(value); };
    put('service', service);
    put('organization', org);
    put('address', info.address);
    put('area', info.area);
    put('phone', info.phone);
    if (col('include') >= 0) rowValues[col('include')] = info.hidden ? 'No' : 'Yes';
    if (col('walk-in') >= 0) rowValues[col('walk-in')] = walk;
    if (/211/.test(info.access || '')) put('who', 'Only through 211');   // 211 referral tag
    DAY_KEYS.forEach((key, i) => {
      const value = schedule[key];
      if (dayCols[i] >= 0 && value && value !== 'Closed') rowValues[dayCols[i]] = asText_(value);
    });
    sheet.appendRow(rowValues);
  });
  return services.join(', ');
}

// Sets an organization's hours for one service on the days sent, adding the row if missing; returns 'updated', 'added' or ''
function updateServicesRows_(org, service, days) {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  if (!sheet || sheet.getLastRow() < 2) return '';
  const lastCol = sheet.getLastColumn();
  const headers = headersOf_(sheet);
  const col = prefix => headers.findIndex(h => h.startsWith(prefix));
  const orgCol = col('organization');
  const serviceCol = col('service');
  if (orgCol < 0 || serviceCol < 0) return '';
  const dayCols = DAY_PREFIXES.map(col);
  const setDays = rowValues => DAY_KEYS.forEach((key, i) => {
    const value = days[key];
    if (dayCols[i] >= 0) rowValues[dayCols[i]] = (value && value !== 'Closed') ? asText_(value) : '';
  });
  const same = (value, wanted) => String(value || '').trim().toLowerCase() === String(wanted).trim().toLowerCase();
  const grid = sheet.getRange(2, 1, sheet.getLastRow() - 1, lastCol).getValues();
  const orgRows = grid.filter(rowValues => same(rowValues[orgCol], org));
  if (!orgRows.length) return '';
  let updated = false;
  grid.forEach((rowValues, idx) => {
    if (!same(rowValues[orgCol], org) || !same(rowValues[serviceCol], service)) return;
    // Writes only the day cells sent in the request
    DAY_KEYS.forEach((key, i) => {
      if (dayCols[i] < 0 || !(key in days)) return;
      const value = days[key];
      sheet.getRange(idx + 2, dayCols[i] + 1).setValue((value && value !== 'Closed') ? asText_(value) : '');
    });
    updated = true;
  });
  if (updated) return 'updated';
  const first = orgRows[0];
  const copy = value => typeof value === 'string' ? asText_(value) : value;
  const rowValues = headers.map((h, i) => ['address', 'area', 'phone', 'walk-in', 'include'].some(p => h.startsWith(p)) ? copy(first[i]) : '');
  rowValues[orgCol] = first[orgCol];
  rowValues[serviceCol] = asText_(service);
  setDays(rowValues);
  sheet.appendRow(rowValues);
  return 'added';
}

// Sets the address, town and phone on every Services row of an organization; a field that differs between its rows is left as is
// Returns { changed: names set, mixed: names left as is }
function updateContact_(org, contact) {
  const sheet = SpreadsheetApp.getActive().getSheetByName('Services');
  const result = { changed: [], mixed: [] };
  if (!sheet || sheet.getLastRow() < 2) return result;
  const headers = headersOf_(sheet);
  const col = prefix => headers.findIndex(h => h.startsWith(prefix));
  const orgCol = col('organization');
  if (orgCol < 0) return result;
  const lower = value => String(value || '').trim().toLowerCase();
  const street = (address, area) => {
    const esc = String(area || '').trim().replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    return esc ? lower(address).replace(new RegExp(',\\s*' + lower(esc) + '$'), '') : lower(address);
  };
  const fields = [['address', 'address'], ['area', 'town'], ['phone', 'phone']];
  const grid = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getDisplayValues();
  const orgRows = grid.map((rowValues, idx) => ({ rowValues, idx })).filter(item => lower(item.rowValues[orgCol]) === lower(org));
  fields.forEach(([prefix, name]) => {
    const c = col(prefix);
    const value = contact[prefix];
    if (c < 0 || !value || !orgRows.length) return;
    if (new Set(orgRows.map(item => lower(item.rowValues[c]))).size > 1) { result.mixed.push(name); return; }
    const current = orgRows[0].rowValues;
    const same = prefix === 'address'
      ? lower(current[c]) === lower(value) || street(current[c], current[col('area')]) === lower(value)
      : lower(current[c]) === lower(value);
    if (same) return;
    orgRows.forEach(item => sheet.getRange(item.idx + 2, c + 1).setValue(asText_(value)));
    result.changed.push(name);
  });
  return result;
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
// Walk-in? column: referral-only places stay off the weekly schedule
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
    const column = [];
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
    if (changed) sheet.getRange(2, walkCol, column.length, 1).setValues(column);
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

// Visitor function: returns the published data the page shows (cached)
function getPageData() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(PAGE_CACHE_KEY);
  if (hit) return JSON.parse(hit);

  let data;
  try {
    data = buildPageData_();
  } catch (err) {
    notifyError_('getPageData', err);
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

  // The Resource Guide flyer is returned separately
  const flyers = readFlyers_(ss);
  const guide = flyers.find(flyer => /resource guide/i.test(flyer.title)) || null;
  const lists = readServices_(ss, settings['Service order']);

  return {
    link: pageLink_(settings['Page link']),
    updated: lastUpdated,
    services: lists.services,
    guide: guide,
    flyers: flyers.filter(flyer => flyer !== guide),
    events: readMedia_(settings['Media folder'])
  };
}

// Link that Share sends: Settings Page link, otherwise the web app address
function pageLink_(setting) {
  if (/^https:\/\/\S+$/i.test(String(setting || ''))) return setting;
  try {
    const url = ScriptApp.getService().getUrl();
    return /\/exec$/.test(String(url || '')) ? url : '';
  } catch (err) {
    return '';
  }
}

// Visitor function: returns one listed flyer as base64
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
const ACCESS_TYPES = ['Walk-in', 'Appointment', 'Through 211'];
const DAY_KEYS = ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'];
const DAY_PREFIXES = DAY_KEYS.map(d => d.toLowerCase()); // Services sheet day column prefixes
const REQUEST_STATUSES = ['Pending', 'Approved', 'Rejected'];

// Creates the requests tab and checks REQUEST_EMAIL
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

// Emails the owner when something fails, with hourly and daily caps; never throws
function notifyError_(where, err) {
  try {
    const to = requestEmail_();
    if (!to || MailApp.getRemainingDailyQuota() <= 0) return;

    const message = String(err && err.message ? err.message : err);
    const detail = err && err.stack ? err.stack : message;
    const cache = CacheService.getScriptCache();
    const key = 'err-' + where + '-' + message.slice(0, 80);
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
  }
}

// Visitor function: checks, saves and emails a request from the page form
// Update: { kind: 'update', org, serviceHours: [{ service, schedule of changed days }], address, town, phone (changed only), details, name, email }
// New:    { kind: 'new', org, serviceHours: [{ service, schedule, access }], address, town, phone, details, name, email }
// Saves one Requests row per service, or one row for an address, town or phone change alone
function submitRequest(form) {
  if (!form || typeof form !== 'object' || Array.isArray(form)) throw new Error('invalid');
  // Hidden field: a request with it filled is dropped
  if (form.website !== '') return { ok: true };
  const kind = form.kind === 'update' ? 'Update' : form.kind === 'new' ? 'New organization' : '';
  const org = cleanInput_(form.org, 150);
  const details = cleanInput_(form.details, 2000);
  const name = cleanInput_(form.name, 100);
  const email = cleanInput_(form.email, 254);
  if (!kind || org.length < 2 || name.length < 2 || !isEmail_(email)) throw new Error('invalid');

  // Checks the services against the published data
  const data = getPageData();
  const entries = checkServiceHours_(form.serviceHours, data);
  const openDays = sched => DAY_KEYS.filter(d => sched[d] && sched[d] !== 'Closed').length;
  let address = '';
  let town = '';
  let phone = '';
  if (kind === 'Update') {
    const known = data.services.flatMap(service => service.rows)
      .map(place => String(place.org || '').trim());
    if (!known.includes(org)) throw new Error('invalid');
    // Optional: address, town and phone
    if (form.address != null) address = cleanInput_(form.address, 200);
    if (form.town != null) town = cleanInput_(form.town, 60);
    if (form.phone != null) {
      phone = cleanInput_(form.phone, 30);
      if (phone && (phone.match(/\d/g) || []).length < 7) throw new Error('invalid');
    }
    if (entries.some(entry => !Object.keys(entry.sched).length)) throw new Error('invalid');
    if (!entries.length && !address && !town && !phone) throw new Error('invalid');
  } else {
    if (!entries.length || entries.some(entry => !openDays(entry.sched))) throw new Error('invalid');
    // Optional: address, town and phone
    address = cleanInput_(form.address, 200);
    town = cleanInput_(form.town, 60);
    phone = cleanInput_(form.phone, 30);
    if (phone && (phone.match(/\d/g) || []).length < 7) throw new Error('invalid');
  }

  const to = requestEmail_();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('busy');
  let firstRow;
  let lastRow;
  let emailing;
  try {
    countRequest_(email); // throws 'busy' over the hourly, daily or per email cap
    emailing = Boolean(to) && MailApp.getRemainingDailyQuota() > 0;
    const sheet = requestsSheet_();
    const received = new Date();
    const rows = entries.length ? entries : [{ service: '', sched: {}, access: '' }];
    rows.forEach(entry => {
      sheet.appendRow([received, kind, asText_(org), asText_(entry.service), kind === 'New organization' ? entry.access : '',
        asText_(address), asText_(town), asText_(phone), ...DAY_KEYS.map(d => asText_(entry.sched[d] || '')),
        asText_(details), asText_(name), asText_(email), 'Pending']);
    });
    lastRow = sheet.getLastRow();
    firstRow = lastRow - rows.length + 1;
    if (!emailing) sheet.getRange(firstRow, REQUEST_HEADERS.length, rows.length, 1).setNote('Not emailed: no address set or daily quota reached.');
  } finally {
    lock.releaseLock();
  }

  if (emailing) {
    const where = firstRow === lastRow ? 'row ' + firstRow : 'rows ' + firstRow + ' to ' + lastRow;
    let body = 'Sent from the public Valley Connect form. Check it before acting on it, ' +
      'and do not open links in it.\n\n' +
      'Request: ' + kind + '\n' + 'Organization: ' + org + '\n';
    if (kind === 'New organization') {
      body += 'Address: ' + address + '\n' + 'Town: ' + town + '\n' +
        'Phone: ' + phone + '\n';
    }
    if (kind === 'Update') {
      if (address) body += 'New address: ' + address + '\n';
      if (town) body += 'New town: ' + town + '\n';
      if (phone) body += 'New phone: ' + phone + '\n';
      if (address || town || phone) body += '(applied to every ' + org + ' row in Services when you approve)\n';
    }
    entries.forEach(entry => {
      const schedLines = DAY_KEYS.map(d => '  ' + d + ': ' + (entry.sched[d] || (kind === 'Update' ? 'no change' : 'Closed'))).join('\n');
      body += '\n' + entry.service + ' hours (applied when you approve its row):\n' + schedLines + '\n';
      if (kind === 'New organization') body += '  How people get it: ' + entry.access + '\n';
    });
    body += '\n' + details + '\n\n' + 'Name: ' + name + '\n' + 'Email: ' + email + '\n\n' +
      'Saved in the ' + REQUESTS_TAB + ' tab, ' + where + ', one row per service. Set a row\'s Status to Approved to publish it.';
    try {
      MailApp.sendEmail({ to: to, subject: 'Valley Connect: ' + kind + ' - ' + org, body: body, name: 'Valley Connect' });
    } catch (err) {
      // Marks the rows when the email fails
      requestsSheet_().getRange(firstRow, REQUEST_HEADERS.length, lastRow - firstRow + 1, 1).setNote('Email failed. The request is saved.');
      notifyError_('submitRequest email', err);
    }
  }
  return { ok: true };
}

// Services and their hours from the form, each a service on the page or Other, no repeats; throws 'invalid' otherwise
function checkServiceHours_(list, data) {
  const allowed = data.services.map(service => service.name).concat('Other');
  if (list == null) return [];
  if (!Array.isArray(list) || list.length > allowed.length) throw new Error('invalid');
  const seen = [];
  return list.map(item => {
    if (!item || typeof item !== 'object' || Array.isArray(item)) throw new Error('invalid');
    const service = String(item.service || '');
    if (!allowed.includes(service) || seen.includes(service)) throw new Error('invalid');
    seen.push(service);
    const access = ACCESS_TYPES.filter(type => String(item.access || '').split(', ').includes(type)).join(', ');
    return { service: service, sched: parseSchedule_(item.schedule), access: access };
  });
}

// Counts one request against the hourly, daily and per email caps (hold the script lock)
function countRequest_(email) {
  const cache = CacheService.getScriptCache();
  const hourKey = 'requests-' + Math.floor(Date.now() / 3600000);
  const hourCount = Number(cache.get(hourKey) || 0);
  const emailKey = 'requests-email-' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(email).toLowerCase()));
  const emailCount = Number(cache.get(emailKey) || 0);

  const dayCount = readDayCount_('REQUESTS_TODAY');

  if (hourCount >= MAX_REQUESTS_PER_HOUR || dayCount >= MAX_REQUESTS_PER_DAY || emailCount >= MAX_REQUESTS_PER_EMAIL) throw new Error('busy');
  cache.put(hourKey, String(hourCount + 1), 3600);
  cache.put(emailKey, String(emailCount + 1), 21600);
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

// Returns the requests tab, creating it if needed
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

  // Header rows: warn before editing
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
// Daily backup: copies every tab into Valley Connect backups, keeping BACKUP_KEEP days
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

  // One daily trigger around 3 AM
  ScriptApp.getProjectTriggers()
    .filter(trigger => ['weeklyBackup', 'dailyBackup'].includes(trigger.getHandlerFunction()))
    .forEach(trigger => ScriptApp.deleteTrigger(trigger));
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(3).create();

  backupNow_();
  Logger.log('Backup made. Daily backups are on.');
}

// Daily backup trigger handler
function dailyBackup(e) {
  const uid = e && typeof e.triggerUid === 'string' ? e.triggerUid : '';
  if (!uid || !ScriptApp.getProjectTriggers().some(trigger => trigger.getUniqueId() === uid)) return;
  try {
    backupNow_();
  } catch (err) {
    notifyError_('dailyBackup', err);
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
    const values = range.getValues().map(row => row.map(value => typeof value === 'string' ? asText_(value) : value));
    copy.getRange(1, 1, range.getNumRows(), range.getNumColumns()).setValues(values); // values only, text kept as text
  });

  // Keeps the newest BACKUP_KEEP backups
  const isBackupTab = name => /^\d{4}-\d{2}-\d{2} \d{4} /.test(name);
  const dates = [...new Set(backup.getSheets().map(s => s.getName()).filter(isBackupTab).map(n => n.slice(0, 10)))]
    .sort().reverse().slice(0, BACKUP_KEEP);
  backup.getSheets().forEach(sheet => {
    const name = sheet.getName();
    if (!(isBackupTab(name) && dates.includes(name.slice(0, 10)))) backup.deleteSheet(sheet);
  });
}

// Cleans form text: strings only, no control characters, trimmed and cut to length
function cleanInput_(value, max) {
  if (typeof value !== 'string') return '';
  let text = value.replace(/[\u0000-\u0008\u000B-\u001F\u007F]/g, '').trim();
  if (max <= 150) text = text.replace(/\s+/g, ' ');
  return text.slice(0, max);
}

// Email address check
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
    if (/https?:|www\.|:\/\/|@|[<>]/i.test(value)) throw new Error('invalid');   // no links or emails in hours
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

// Services sheet: schedule services grouped in Settings Service order
function readServices_(ss, serviceOrder) {
  const empty = { services: [] };
  const sheet = ss.getSheetByName('Services');
  if (!sheet) return empty;

  const rows = sheet.getDataRange().getDisplayValues();
  const headers = rows.shift().map(h => h.trim().toLowerCase());
  const col = name => headers.findIndex(h => h.startsWith(name));
  const dayCols = DAY_PREFIXES.map(col);

  // Walk-in? = No               -> skipped (referral-only places), unless Who it serves has 211
  // Walk-in? = Appointment      -> shown with Appointment needed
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
      region: col('region') >= 0 ? row[col('region')] : '', // optional, blank means Lehigh Valley
      phone: row[col('phone')],
      days: dayCols.map(c => (c >= 0 && !/^(closed|cerrado)\.?$/i.test(row[c].trim()) ? row[c].trim() : '')),
      notes: col('notes') >= 0 ? row[col('notes')] : '',
      who: who,                                               // optional column: Who it serves
      about: col('about') >= 0 ? row[col('about')] : '',      // optional column
      website: col('website') >= 0 ? row[col('website')] : '', // optional column
      appointment: col('walk-in') >= 0 && /^appointment/i.test(String(row[col('walk-in')]).trim())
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

// Flyers sheet: title, Spanish title, Drive link, Show? (No hides the row)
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
