/**
 * BDDC — Pet Medical Tracker (Apps Script backend / JSON API)
 *
 * Front end: https://board.bigdogsdontcry.com/medical/  (medical/index.html in BDDC_Apps)
 *
 * First-time setup (in the Apps Script editor):
 *   1. Run setup()                 -> creates the "BDDC Pet Medical Tracker" spreadsheet
 *                                     (or uses CONFIG.TRACKER_SPREADSHEET_ID) and imports
 *                                     current pets from Data Notes. The log shows its URL.
 *   2. Put the coordinator's email in CONFIG.REMINDER_EMAILS, then run setupWeeklyReminder()
 *   3. Deploy > New deployment > Web app   Execute as: Me   Who has access: Anyone
 *   4. Copy the /exec URL into API_URL in medical/index.html
 * After code changes: Deploy > Manage deployments > (pencil) > Version: New version > Deploy
 */

const CONFIG = {
  // Pet source: the Data Notes tab (same sheet as Permission to Treat)
  SOURCE_SPREADSHEET_ID: '1KYAGmhyYgVpFKmpXmxEUd9kvqMnMKrz4p5TzKKG5VRU',
  SOURCE_SHEET_GID: 870199103,
  SOURCE_SHEET_NAME: 'Data Notes',
  // Pawlytics statuses that mean "in our care". Pets with any other status (adopted, transferred, …)
  // are kept out of the due lists unless someone activates them for medical care.
  // Matching ignores case, spaces and underscores. Run logStatusCounts() to see the statuses in Data Notes.
  IN_CARE_STATUSES: ['Adoptable', 'Needs Foster', 'Needing Foster', 'Medical Hold', 'Pending', 'Adoption Pending'],
  SYNC_EVERY_MINUTES: 10,

  // Leave blank to let setup() create a new spreadsheet, or paste an existing spreadsheet ID
  TRACKER_SPREADSHEET_ID: '',

  TIMEZONE: 'America/Chicago',

  // Weekly reminder email (Mondays, 8am). Example: ['medical@bigdogsdontcry.org']
  REMINDER_EMAILS: [],
  REMINDER_DUE_WINDOW_DAYS: 14,
  TRACKER_URL: 'https://board.bigdogsdontcry.com/medical/'
};

const PROP_SS = 'TRACKER_SPREADSHEET_ID';

const SHEETS = {
  Pets: ['PetKey', 'PawlyticsID', 'Name', 'Species', 'Breed', 'Sex', 'DOB', 'Weight', 'Altered', 'AlteredDate',
         'Status', 'ArchivedReason', 'ArchivedDate', 'ArchivedBy', 'Source', 'SourceStatus', 'Notes', 'AddedAt', 'UpdatedAt',
         'KeepActive', 'AlteredSource'],
  Records: ['RecordID', 'PetKey', 'Type', 'Product', 'DateGiven', 'NextDue', 'Clinic', 'Notes',
            'EnteredBy', 'EnteredAt', 'UpdatedAt', 'Deleted'],
  Log: ['Timestamp', 'User', 'Action', 'PetKey', 'RecordID', 'Details']
};

const ARCHIVE_REASONS = ['Adopted', 'Transferred', 'Returned to owner', 'Deceased', 'Other'];

/* =========================== Setup =========================== */

function setup() {
  const props = PropertiesService.getScriptProperties();
  let id = CONFIG.TRACKER_SPREADSHEET_ID || props.getProperty(PROP_SS);
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create('BDDC Pet Medical Tracker');
    id = ss.getId();
  }
  props.setProperty(PROP_SS, id);

  Object.keys(SHEETS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]);
    sh.setFrozenRows(1);
  });
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);

  const added = syncPets_(true);
  Logger.log('Tracker spreadsheet: ' + ss.getUrl());
  Logger.log('Pets imported from Data Notes: ' + added);
}

function setupWeeklyReminder() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'sendWeeklyReminder')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('sendWeeklyReminder')
    .timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  Logger.log('Weekly reminder scheduled for Mondays at 8am to: ' + (CONFIG.REMINDER_EMAILS.join(', ') || '(no emails set yet)'));
}

/* =========================== API =========================== */

function doGet() {
  let out;
  try { out = { ok: true, data: getData_() }; }
  catch (err) { out = { ok: false, error: err.message }; }
  return json_(out);
}

function doPost(e) {
  let out;
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    lock.waitLock(20000);
    locked = true;
    const user = clean_(req.user) || 'Unknown';
    const handler = ACTIONS[req.action];
    if (!handler) throw new Error('Unknown action: ' + req.action);
    const result = handler(req, user) || {};
    out = Object.assign({ ok: true }, result, { data: getData_() });
  } catch (err) {
    out = { ok: false, error: err.message };
  } finally {
    if (locked) lock.releaseLock();
  }
  return json_(out);
}

const ACTIONS = {
  addRecords(req, user) {
    const keys = Array.isArray(req.petKeys) ? req.petKeys : [];
    if (!keys.length) throw new Error('Choose at least one pet.');
    const rec = validateRecord_(req.record);
    const pets = table_('Pets');
    const petMap = indexBy_(pets.rows, 'PetKey');
    keys.forEach(k => { if (!petMap[k]) throw new Error('Pet not found: ' + k); });

    const recs = table_('Records');
    const now = nowStamp_();
    const created = keys.map(k => Object.assign({
      RecordID: newId_('R'), PetKey: k, EnteredBy: user, EnteredAt: now, UpdatedAt: now, Deleted: ''
    }, rec));
    appendRows_(recs, created);

    if (rec.Type === 'Spay/Neuter') {
      keys.forEach(k => { Object.assign(petMap[k], { Altered: 'Yes', AlteredDate: rec.DateGiven, AlteredSource: 'Tracker', UpdatedAt: now }); });
      writeAll_(pets);
    }
    log_(user, 'Added ' + rec.Type, keys.join(','), created.map(c => c.RecordID).join(','),
         [rec.Product, rec.DateGiven, rec.Clinic].filter(String).join(' | '));
    return { added: created.length };
  },

  updateRecord(req, user) {
    const recs = table_('Records');
    const row = recs.rows.find(r => r.RecordID === req.recordId && r.Deleted !== 'Yes');
    if (!row) throw new Error('Record not found.');
    const rec = validateRecord_(req.record);
    const before = [row.Type, row.Product, row.DateGiven, row.NextDue, row.Clinic].join(' | ');
    Object.assign(row, rec, { UpdatedAt: nowStamp_() });
    writeRow_(recs, row);
    if (rec.Type === 'Spay/Neuter') setAltered_(row.PetKey, rec.DateGiven);
    log_(user, 'Edited record', row.PetKey, row.RecordID, 'Before: ' + before);
  },

  deleteRecord(req, user) {
    const recs = table_('Records');
    const row = recs.rows.find(r => r.RecordID === req.recordId && r.Deleted !== 'Yes');
    if (!row) throw new Error('Record not found.');
    row.Deleted = 'Yes';
    row.UpdatedAt = nowStamp_();
    writeRow_(recs, row);
    log_(user, 'Removed record', row.PetKey, row.RecordID, [row.Type, row.Product, row.DateGiven].join(' | '));
  },

  archivePet(req, user) {
    const pets = table_('Pets');
    const pet = pets.rows.find(p => p.PetKey === req.petKey);
    if (!pet) throw new Error('Pet not found.');
    const reason = ARCHIVE_REASONS.includes(req.reason) ? req.reason : 'Other';
    const date = isIsoDate_(req.date) ? req.date : todayIso_();
    Object.assign(pet, { Status: 'Archived', ArchivedReason: reason, ArchivedDate: date, ArchivedBy: user, KeepActive: '', UpdatedAt: nowStamp_() });
    writeRow_(pets, pet);
    log_(user, 'Archived pet', pet.PetKey, '', reason + ' ' + date);
  },

  restorePet(req, user) {
    const pets = table_('Pets');
    const pet = pets.rows.find(p => p.PetKey === req.petKey);
    if (!pet) throw new Error('Pet not found.');
    // A pet Pawlytics shows as out of care (e.g. adopted but still needs care) stays active until archived again
    const keep = pet.Source !== 'Manual' && !isInCare_(pet.SourceStatus);
    Object.assign(pet, { Status: 'Active', ArchivedReason: '', ArchivedDate: '', ArchivedBy: '', KeepActive: keep ? 'Yes' : '', UpdatedAt: nowStamp_() });
    writeRow_(pets, pet);
    log_(user, keep ? 'Activated for medical care' : 'Restored pet', pet.PetKey, '', pet.SourceStatus || '');
  },

  addPet(req, user) {
    const p = req.pet || {};
    const name = clean_(p.Name);
    if (!name) throw new Error('Pet name is required.');
    const pets = table_('Pets');
    const now = nowStamp_();
    const pet = {
      PetKey: newId_('M'), Name: name, Species: ['dog', 'cat', 'other'].includes(p.Species) ? p.Species : 'dog',
      Breed: clean_(p.Breed), Sex: clean_(p.Sex), DOB: isIsoDate_(p.DOB) ? p.DOB : '', Weight: clean_(p.Weight),
      Altered: p.Altered === 'Yes' ? 'Yes' : 'No', Status: 'Active', Source: 'Manual', Notes: clean_(p.Notes),
      AddedAt: now, UpdatedAt: now
    };
    appendRows_(pets, [pet]);
    log_(user, 'Added pet', pet.PetKey, '', name);
    return { petKey: pet.PetKey };
  },

  updatePet(req, user) {
    const pets = table_('Pets');
    const pet = pets.rows.find(p => p.PetKey === req.petKey);
    if (!pet) throw new Error('Pet not found.');
    const p = req.pet || {};
    // Imported pets get Name/Breed/etc. from Data Notes, so only notes and altered status are editable here
    const fields = pet.Source === 'Manual'
      ? ['Name', 'Species', 'Breed', 'Sex', 'DOB', 'Weight', 'Altered', 'AlteredDate', 'Notes']
      : ['Altered', 'AlteredDate', 'Notes'];
    fields.forEach(f => {
      if (!(f in p)) return;
      if (f === 'DOB' || f === 'AlteredDate') pet[f] = isIsoDate_(p[f]) ? p[f] : '';
      else if (f === 'Altered') {
        const v = p[f] === 'Yes' ? 'Yes' : 'No';
        if (v !== pet.Altered) pet.AlteredSource = 'Tracker';
        pet[f] = v;
      }
      else if (f === 'Species') pet[f] = ['dog', 'cat', 'other'].includes(p[f]) ? p[f] : pet[f];
      else pet[f] = clean_(p[f]);
    });
    if (!pet.Name) throw new Error('Pet name is required.');
    pet.UpdatedAt = nowStamp_();
    writeRow_(pets, pet);
    log_(user, 'Edited pet', pet.PetKey, '', fields.filter(f => f in p).join(', '));
  }
};

function getData_() {
  syncPets_(false);
  const pets = table_('Pets').rows.map(p => {
    const o = strip_(p);
    o.InCare = p.Source === 'Manual' || isInCare_(p.SourceStatus) ? 'Yes' : 'No';
    return o;
  });
  const records = table_('Records').rows.filter(r => r.Deleted !== 'Yes').map(strip_);
  const clinics = Array.from(new Set(records.map(r => r.Clinic).filter(String))).sort();
  return { today: todayIso_(), pets: pets, records: records, clinics: clinics, archiveReasons: ARCHIVE_REASONS };
}

/* =========================== Pet import =========================== */

/**
 * Brings every Data Notes pet into the Pets tab and keeps it in step with Pawlytics:
 *  - name, breed, sex, DOB, weight and status are refreshed
 *  - spayed/neutered comes from Data Notes unless someone set it in the tracker
 *  - pets whose status is not "in care" are archived (ArchivedBy = Pawlytics), unless someone
 *    activated them for medical care (KeepActive); they come back when the status returns to in care
 *  - pets someone archived by hand stay archived
 * Returns the number of pets added.
 */
function syncPets_(force) {
  const cache = CacheService.getScriptCache();
  if (!force && cache.get('petsSynced')) return 0;

  const src = readSource_();
  const pets = table_('Pets');
  const byKey = indexBy_(pets.rows, 'PetKey');
  const now = nowStamp_(), today = todayIso_();
  const toAdd = [];
  let changed = false;

  src.forEach(s => {
    const key = 'P' + s.id;
    const inCare = isInCare_(s.status);
    const ex = byKey[key];
    if (!ex) {
      const pet = {
        PetKey: key, PawlyticsID: s.id, Name: s.name, Species: s.species, Breed: s.breed, Sex: s.sex,
        DOB: s.dob, Weight: s.weight, Altered: s.altered ? 'Yes' : 'No', AlteredSource: 'Data Notes',
        Status: inCare ? 'Active' : 'Archived', Source: 'Data Notes', SourceStatus: s.status, AddedAt: now, UpdatedAt: now
      };
      if (!inCare) Object.assign(pet, { ArchivedReason: s.status || 'Not in care', ArchivedDate: today, ArchivedBy: 'Pawlytics' });
      toAdd.push(pet);
      byKey[key] = pet;
      return;
    }

    const before = JSON.stringify(ex);
    const upd = { Name: s.name, Species: s.species, Breed: s.breed, Sex: s.sex, DOB: s.dob, Weight: s.weight, SourceStatus: s.status };
    Object.keys(upd).forEach(k => { if (upd[k] && String(ex[k]) !== String(upd[k])) ex[k] = upd[k]; });

    if (s.altered && ex.Altered !== 'Yes') Object.assign(ex, { Altered: 'Yes', AlteredSource: 'Data Notes' });
    else if (!s.altered && ex.Altered === 'Yes' && ex.AlteredSource !== 'Tracker') Object.assign(ex, { Altered: 'No', AlteredDate: '' });

    if (inCare) {
      if (ex.Status === 'Archived' && ex.ArchivedBy === 'Pawlytics') {
        Object.assign(ex, { Status: 'Active', ArchivedReason: '', ArchivedDate: '', ArchivedBy: '' });
      }
      if (ex.KeepActive) ex.KeepActive = '';
    } else if (ex.Status === 'Active' && ex.KeepActive !== 'Yes') {
      Object.assign(ex, { Status: 'Archived', ArchivedReason: s.status || 'Not in care', ArchivedDate: today, ArchivedBy: 'Pawlytics' });
    } else if (ex.Status === 'Archived' && ex.ArchivedBy === 'Pawlytics' && ex.ArchivedReason !== (s.status || 'Not in care')) {
      ex.ArchivedReason = s.status || 'Not in care';
    }

    if (JSON.stringify(ex) !== before) { ex.UpdatedAt = now; changed = true; }
  });

  if (changed) writeAll_(pets);
  if (toAdd.length) appendRows_(pets, toAdd);
  cache.put('petsSynced', '1', CONFIG.SYNC_EVERY_MINUTES * 60);
  return toAdd.length;
}

function normStatus_(s) { return String(s || '').toLowerCase().replace(/[^a-z]/g, ''); }
function isInCare_(status) {
  const n = normStatus_(status);
  return !!n && CONFIG.IN_CARE_STATUSES.some(x => normStatus_(x) === n);
}

/** Run from the editor: how many Data Notes pets have each status, and which count as in care. */
function logStatusCounts() {
  const counts = {};
  readSource_().forEach(s => { const k = s.status || '(blank)'; counts[k] = (counts[k] || 0) + 1; });
  Object.keys(counts).sort().forEach(k => Logger.log((isInCare_(k) ? '[in care] ' : '[hidden]  ') + k + ': ' + counts[k]));
}

function readSource_() {
  const ss = SpreadsheetApp.openById(CONFIG.SOURCE_SPREADSHEET_ID);
  const sheet = ss.getSheets().find(s => s.getSheetId() === CONFIG.SOURCE_SHEET_GID) || ss.getSheetByName(CONFIG.SOURCE_SHEET_NAME);
  if (!sheet) throw new Error('Data Notes sheet not found.');
  const range = sheet.getDataRange();
  const values = range.getValues();
  const display = range.getDisplayValues();
  const headers = values[0].map(h => String(h).trim().toLowerCase());
  const col = names => names.map(n => headers.indexOf(n)).filter(i => i >= 0);
  const C = {
    id: col(['id']), name: col(['name']), species: col(['species']),
    breed: col(['breed (dog)', 'breed (cat)', 'breed (small animal)']), gender: col(['gender']),
    altered: col(['altered (boolean)', 'altered']), wLbs: col(['weight (lbs)']), wVal: col(['weight (value)']),
    dob: col(['estimated birth date']), status: col(['status'])
  };
  if (!C.id.length || !C.name.length) throw new Error('Data Notes is missing its ID or Name column.');

  const out = [];
  for (let r = 1; r < values.length; r++) {
    const get = cols => {
      for (const c of cols) {
        const v = values[r][c];
        if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd');
        const s = String(display[r][c] || '').trim();
        if (s) return s;
      }
      return '';
    };
    const id = get(C.id), name = get(C.name);
    if (!id || !name) continue;
    const sp = get(C.species).toLowerCase();
    const gender = get(C.gender);
    const lbs = get(C.wLbs) || get(C.wVal);
    out.push({
      id: id, name: name,
      species: /cat|feline/.test(sp) ? 'cat' : (!sp || /dog|canine/.test(sp)) ? 'dog' : 'other',
      breed: get(C.breed),
      sex: gender ? gender.charAt(0).toUpperCase() + gender.slice(1).toLowerCase() : '',
      dob: toIso_(get(C.dob)),
      weight: lbs ? (/^[\d.]+$/.test(lbs) ? lbs + ' lbs' : lbs) : '',
      altered: /^(true|yes|y|1|altered)$/i.test(get(C.altered)),
      status: get(C.status)
    });
  }
  return out;
}

/* =========================== Weekly reminder =========================== */

function sendWeeklyReminder() {
  if (!CONFIG.REMINDER_EMAILS.length) { Logger.log('Set CONFIG.REMINDER_EMAILS first.'); return; }
  const d = getData_();
  const items = dueItems_(d.pets, d.records, CONFIG.REMINDER_DUE_WINDOW_DAYS, d.today);
  const notAltered = d.pets.filter(p => p.Status === 'Active' && p.Altered !== 'Yes');
  const overdue = items.filter(i => i.overdue).length;
  const soon = items.length - overdue;

  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const row = i => '<tr><td style="padding:6px 10px;border-bottom:1px solid #eee"><b>' + esc(i.pet.Name) + '</b></td>' +
    '<td style="padding:6px 10px;border-bottom:1px solid #eee">' + esc(i.type + (i.product ? ' (' + i.product + ')' : '')) + '</td>' +
    '<td style="padding:6px 10px;border-bottom:1px solid #eee;color:' + (i.overdue ? '#C0392B' : '#B26B00') + '">' +
    esc(prettyDate_(i.nextDue)) + (i.overdue ? ' — overdue' : '') + '</td></tr>';
  const table = list => '<table style="border-collapse:collapse;font:14px Arial,sans-serif;width:100%">' + list.map(row).join('') + '</table>';

  let html = '<div style="font:14px Arial,sans-serif;color:#3F3B3A;max-width:640px">' +
    '<h2 style="margin:0 0 4px">Pet medical: week of ' + esc(prettyDate_(d.today)) + '</h2>' +
    '<p style="margin:0 0 16px;color:#8A8280">' + overdue + ' overdue · ' + soon + ' due in the next ' + CONFIG.REMINDER_DUE_WINDOW_DAYS + ' days · ' +
    notAltered.length + ' not yet spayed/neutered</p>';
  if (items.length) html += table(items);
  else html += '<p>Nothing due in the next ' + CONFIG.REMINDER_DUE_WINDOW_DAYS + ' days. 🎉</p>';
  if (notAltered.length) {
    html += '<h3 style="margin:20px 0 6px">Not yet spayed/neutered</h3><p>' + notAltered.map(p => esc(p.Name)).join(', ') + '</p>';
  }
  html += '<p style="margin-top:20px"><a href="' + CONFIG.TRACKER_URL + '" style="background:#EA3C85;color:#fff;padding:10px 18px;border-radius:999px;text-decoration:none">Open the Medical Tracker</a></p></div>';

  MailApp.sendEmail({
    to: CONFIG.REMINDER_EMAILS.join(','),
    subject: 'BDDC pet medical: ' + overdue + ' overdue, ' + soon + ' due soon',
    htmlBody: html
  });
}

function dueItems_(pets, records, windowDays, today) {
  const active = {};
  pets.forEach(p => { if (p.Status === 'Active') active[p.PetKey] = p; });
  const latest = {};
  records.forEach(r => {
    if (!active[r.PetKey]) return;
    const k = r.PetKey + '|' + r.Type;
    if (!latest[k] || r.DateGiven > latest[k].DateGiven) latest[k] = r;
  });
  const limit = addDaysIso_(today, windowDays);
  return Object.keys(latest).map(k => latest[k])
    .filter(r => r.NextDue && r.NextDue <= limit)
    .map(r => ({ pet: active[r.PetKey], type: r.Type, product: r.Product, nextDue: r.NextDue, overdue: r.NextDue < today }))
    .sort((a, b) => a.nextDue < b.nextDue ? -1 : a.nextDue > b.nextDue ? 1 : 0);
}

/* =========================== Sheet helpers =========================== */

function ss_() {
  const id = PropertiesService.getScriptProperties().getProperty(PROP_SS);
  if (!id) throw new Error('The tracker is not set up yet. Run setup() in Apps Script.');
  return SpreadsheetApp.openById(id);
}

function table_(name) {
  const sh = ss_().getSheetByName(name);
  if (!sh) throw new Error('Missing "' + name + '" tab. Run setup() again.');
  const headers = SHEETS[name];
  const last = sh.getLastRow();
  const values = last > 1 ? sh.getRange(2, 1, last - 1, headers.length).getValues() : [];
  const rows = values.map((r, i) => {
    const o = { _row: i + 2 };
    headers.forEach((h, j) => { o[h] = norm_(r[j]); });
    return o;
  });
  return { sh: sh, headers: headers, rows: rows };
}

function writeRow_(t, obj) {
  t.sh.getRange(obj._row, 1, 1, t.headers.length).setValues([t.headers.map(h => cell_(obj[h]))]);
}

function writeAll_(t) {
  if (!t.rows.length) return;
  t.sh.getRange(2, 1, t.rows.length, t.headers.length).setValues(t.rows.map(o => t.headers.map(h => cell_(o[h]))));
}

function appendRows_(t, objs) {
  if (!objs.length) return;
  const start = t.sh.getLastRow() + 1;
  t.sh.getRange(start, 1, objs.length, t.headers.length).setValues(objs.map(o => t.headers.map(h => cell_(o[h]))));
  objs.forEach((o, i) => { o._row = start + i; t.rows.push(o); });
}

function log_(user, action, petKey, recordId, details) {
  const sh = ss_().getSheetByName('Log');
  sh.appendRow([nowStamp_(), cell_(user), action, petKey, recordId, cell_(details)]);
}

function strip_(o) { const c = Object.assign({}, o); delete c._row; return c; }
function indexBy_(rows, key) { const m = {}; rows.forEach(r => { m[r[key]] = r; }); return m; }

/* =========================== Value helpers =========================== */

function validateRecord_(r) {
  r = r || {};
  const type = clean_(r.Type);
  if (!type) throw new Error('Choose what was given.');
  if (!isIsoDate_(r.DateGiven)) throw new Error('Enter the date it was given.');
  if (r.NextDue && !isIsoDate_(r.NextDue)) throw new Error('Next due date is not a valid date.');
  return {
    Type: type, Product: clean_(r.Product), DateGiven: r.DateGiven, NextDue: r.NextDue || '',
    Clinic: clean_(r.Clinic), Notes: clean_(r.Notes)
  };
}

function setAltered_(petKey, date) {
  const pets = table_('Pets');
  const pet = pets.rows.find(p => p.PetKey === petKey);
  if (!pet) return;
  Object.assign(pet, { Altered: 'Yes', AlteredDate: date, AlteredSource: 'Tracker', UpdatedAt: nowStamp_() });
  writeRow_(pets, pet);
}

/** Sheet cell value: dates as yyyy-mm-dd text, and text that Sheets would treat as a formula is escaped. */
function cell_(v) {
  if (v == null) return '';
  const s = String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function norm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  if (v === null || v === undefined) return '';
  return String(v);
}

function clean_(s) { return String(s == null ? '' : s).trim().slice(0, 1000); }
function isIsoDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')); }
function newId_(prefix) { return prefix + Utilities.getUuid().replace(/-/g, '').slice(0, 10); }
function todayIso_() { return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd'); }
function nowStamp_() { return Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm'); }

function addDaysIso_(iso, days) {
  const d = new Date(iso + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + days);
  return d.toISOString().slice(0, 10);
}

/** Accepts yyyy-mm-dd or m/d/yyyy; returns yyyy-mm-dd or ''. */
function toIso_(s) {
  s = String(s || '').trim();
  if (isIsoDate_(s)) return s;
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2) : '';
}

function prettyDate_(iso) {
  const m = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  const p = String(iso).split('-');
  return p.length === 3 ? m[+p[1] - 1] + ' ' + (+p[2]) + ', ' + p[0] : iso;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
