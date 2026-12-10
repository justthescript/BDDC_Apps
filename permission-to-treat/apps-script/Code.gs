/**
 * BDDC — Permission to Treat web app
 * Backend API: returns pets from the "Data Notes" tab as JSON.
 * The form itself is hosted on GitHub Pages (permission-to-treat/index.html).
 *
 * Deploy: Deploy > New deployment > Web app
 *   Execute as: Me   |   Who has access: Anyone
 * After any change: Deploy > Manage deployments > (pencil) > Version: New version > Deploy
 */

const CONFIG = {
  SPREADSHEET_ID: '1KYAGmhyYgVpFKmpXmxEUd9kvqMnMKrz4p5TzKKG5VRU',
  SHEET_GID: 870199103,          // "Data Notes" tab (gid from the URL)
  SHEET_NAME: 'Data Notes',      // fallback if the gid ever changes
  HEADER_ROW: 1,
  TIMEZONE: 'America/Chicago',
  DATE_FORMAT: 'MM/dd/yyyy',

  // Header names, case-insensitive. For each field, the first non-empty column wins.
  COLUMNS: {
    name:        ['name'],
    species:     ['species'],
    breed:       ['breed (dog)', 'breed (cat)', 'breed (small animal)'],
    gender:      ['gender'],
    altered:     ['altered (boolean)', 'altered'],
    weightLbs:   ['weight (lbs)'],
    weightValue: ['weight (value)'],
    weightUnit:  ['weight (unit)'],
    dob:         ['estimated birth date'],
    status:      ['status']
  },

  // Never shown (case-insensitive). [] = show all.
  HIDE_STATUSES: ['deceased', 'transferred'],
  // Shown only when "Include adopted pets" is checked
  ADOPTED_STATUSES: ['adopted']
};

/**
 * JSON API for the GitHub Pages front end (permission-to-treat/index.html).
 * GET  .../exec            -> { today, pets:[...] }
 * Errors come back as        { error: "message" }
 */
function doGet() {
  let payload;
  try { payload = getPets(); }
  catch (e) { payload = { error: e.message }; }
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/** Returns { today, pets:[{id,name,status,adopted,species,breed,sex,weight,dob}] } */
function getPets() {
  const sheet = getSheet_();
  const range = sheet.getDataRange();
  const values = range.getValues();
  const display = range.getDisplayValues();
  const headers = values[CONFIG.HEADER_ROW - 1].map(h => String(h).trim().toLowerCase());

  // field -> list of column indexes, in alias priority order
  const cols = {};
  Object.keys(CONFIG.COLUMNS).forEach(key => {
    cols[key] = CONFIG.COLUMNS[key].map(a => headers.indexOf(a)).filter(i => i >= 0);
  });
  if (!cols.name.length) {
    throw new Error('Could not find a Name column in "' + sheet.getName() + '".');
  }

  const hide = CONFIG.HIDE_STATUSES.map(s => s.toLowerCase());
  const adoptedSet = CONFIG.ADOPTED_STATUSES.map(s => s.toLowerCase());
  const pets = [];
  for (let r = CONFIG.HEADER_ROW; r < values.length; r++) {
    const get = key => firstValue_(values, display, r, cols[key]);
    const name = get('name');
    if (!name) continue;
    const status = get('status');
    if (hide.includes(status.toLowerCase())) continue;

    pets.push({
      id: r + 1, // sheet row number
      name: name,
      status: status,
      adopted: adoptedSet.includes(status.toLowerCase()),
      species: /cat|feline/i.test(get('species')) ? 'cat' : 'dog',
      breed: get('breed'),
      sex: formatSex_(get('gender'), get('altered')),
      weight: formatWeight_(get('weightLbs'), get('weightValue'), get('weightUnit')),
      dob: get('dob')
    });
  }
  pets.sort((a, b) => a.name.localeCompare(b.name));
  return {
    today: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, CONFIG.DATE_FORMAT),
    pets: pets
  };
}

/** First non-empty value among the given columns; dates formatted. */
function firstValue_(values, display, r, colList) {
  for (const c of colList) {
    const v = values[r][c];
    if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, CONFIG.DATE_FORMAT);
    const s = String(display[r][c] || '').trim();
    if (s) return s;
  }
  return '';
}

/** "FEMALE" + altered -> "Female (Spayed)"; "MALE" + altered -> "Male (Neutered)" */
function formatSex_(gender, altered) {
  if (!gender) return '';
  const g = gender.charAt(0).toUpperCase() + gender.slice(1).toLowerCase();
  const isAltered = /^(true|yes|y|1|altered)$/i.test(String(altered).trim());
  if (!isAltered) return g;
  if (/^f/i.test(g)) return g + ' (Spayed)';
  if (/^m/i.test(g)) return g + ' (Neutered)';
  return g + ' (Altered)';
}

/** Prefer "Weight (lbs)", fall back to Value + Unit; bare numbers get "lbs". */
function formatWeight_(lbs, value, unit) {
  if (lbs) return /^[\d.]+$/.test(lbs) ? lbs + ' lbs' : lbs;
  if (!value) return '';
  if (!unit) return /^[\d.]+$/.test(value) ? value + ' lbs' : value;
  const u = unit.toLowerCase();
  return value + ' ' + (u.startsWith('pound') || u === 'lb' || u === 'lbs' ? 'lbs'
                     : u.startsWith('kilo') || u === 'kg' ? 'kg' : unit);
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
  return ss.getSheets().find(s => s.getSheetId() === CONFIG.SHEET_GID) ||
         ss.getSheetByName(CONFIG.SHEET_NAME) ||
         (() => { throw new Error('Sheet "' + CONFIG.SHEET_NAME + '" not found.'); })();
}

/** Run from the editor to check what the dropdown will show. */
function logHeaders() {
  const sheet = getSheet_();
  Logger.log('Tab: ' + sheet.getName());
  const res = getPets();
  const adopted = res.pets.filter(p => p.adopted).length;
  Logger.log('Pets found: ' + res.pets.length + ' (' + adopted + ' adopted)');
  res.pets.slice(0, 5).forEach(p => Logger.log(JSON.stringify(p)));
}

/** Run from the editor to see how many rows have each Status value. */
function logStatusCounts() {
  const values = getSheet_().getDataRange().getValues();
  const col = values[0].map(h => String(h).trim().toLowerCase()).indexOf('status');
  const counts = {};
  values.slice(1).forEach(r => {
    const s = String(r[col]).trim() || '(blank)';
    counts[s] = (counts[s] || 0) + 1;
  });
  Logger.log(JSON.stringify(counts, null, 2));
}
