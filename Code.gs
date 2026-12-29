/**
 * TVS Complaint Tracker - Google Apps Script API + Sheet setup.
 *
 * Paste this whole file into Extensions > Apps Script of the Google Sheet.
 * There are no secrets in this file. Dealer tokens live only in the Dealers tab.
 *
 * @OnlyCurrentDoc
 */

const TZ = 'Asia/Colombo';
const MAX_BACKDATE_DAYS = 365;   // a received date older than this is treated as a typing mistake
const UNDO_MINUTES = 15;         // how long a dealer can undo a close
const NOTE_MAX = 500;            // letters in the description of a complaint
const OVERDUE_DAYS = 7;          // "open more than 7 days"

const SH = {
  summary: 'Summary',
  overdue: 'Open over ' + OVERDUE_DAYS + ' days',
  complaints: 'Complaints',
  dealers: 'Dealers',
  logins: 'Logins',
  problems: 'Problem Types',
  settings: 'Settings'
};

// Complaints columns (1-based). Do not reorder the columns in the Sheet.
const C = {
  id: 1, dealerCode: 2, dealerName: 3, type: 4, kind: 5, vehicle: 6, problems: 7, note: 8,
  received: 9, solved: 10, status: 11, days: 12, openedAt: 13, closedAt: 14, requestId: 15
};
const COMPLAINT_HEADERS = [
  'ID', 'Dealer Code', 'Dealer Name', '2W/3W', 'Number Type', 'Vehicle Number', 'Problems', 'Note',
  'Received Date', 'Solved Date', 'Status', 'Days', 'Open Entry Time', 'Close Entry Time', 'Request ID'
];
const COMPLAINT_FORMATS = [
  '@', '@', '@', '@', '@', '@', '@', '@',
  'yyyy-mm-dd', 'yyyy-mm-dd', 'General', '0', 'yyyy-mm-dd hh:mm:ss', 'yyyy-mm-dd hh:mm:ss', '@'
];

// Dealers columns (1-based)
const D = { code: 1, name: 2, types: 3, active: 4, token: 5, link: 6, phone: 7 };
const DEALER_HEADERS = ['Dealer Code', 'Dealer Name', 'Vehicle Types', 'Active', 'Token (secret)', 'Private Link', 'Phone'];

// Logins columns (1-based). One row per person; a dealer can have several.
const L = { time: 1, code: 2, name: 3, phone: 4, check: 5, approve: 6, last: 7, salt: 8, hash: 9 };
const LOGIN_HEADERS = ['Requested', 'Dealer Code', 'Dealer Name', 'Phone', 'Phone Check', 'Approve', 'Last Login', 'Salt', 'PIN Hash'];
const MAX_WRONG_PINS = 5;        // then the dealer code is locked for LOCK_MINUTES
const LOCK_MINUTES = 15;
const MAX_PENDING = 3;           // waiting requests per dealer
const MAX_PENDING_TOTAL = 500;

const DEFAULT_PROBLEMS = [
  ['Engine', 'එන්ජිම', 'Both', 'இன்ஜின்'],
  ['Starting', 'ස්ටාර්ට් වීම', 'Both', 'ஸ்டார்ட் ஆவது'],
  ['Brakes', 'බ්‍රේක්', 'Both', 'பிரேக்'],
  ['Clutch / Gear', 'ක්ලච් / ගියර්', 'Both', 'கிளட்ச் / கியர்'],
  ['Electrical', 'විදුලි පද්ධතිය', 'Both', 'மின் அமைப்பு'],
  ['Battery', 'බැටරිය', 'Both', 'பேட்டரி'],
  ['Suspension', 'සස්පෙන්ෂන්', 'Both', 'சஸ்பென்ஷன்'],
  ['Steering', 'සුක්කානම', 'Both', 'ஸ்டீயரிங்'],
  ['Tyre / Wheel', 'ටයර් / රෝද', 'Both', 'டயர் / சக்கரம்'],
  ['Chain', 'චේන් එක', '2W', 'செயின்'],
  ['Fuel use', 'ඉන්ධන වැය', 'Both', 'எரிபொருள் செலவு'],
  ['Oil leak', 'ඔයිල් කාන්දුව', 'Both', 'ஆயில் கசிவு'],
  ['Noise', 'ශබ්දය', 'Both', 'சத்தம்'],
  ['Body / Paint', 'බොඩි / පේන්ට්', 'Both', 'பாடி / பெயிண்ட்'],
  ['Other', 'වෙනත්', 'Both', 'மற்றவை']
];

/* ===================== Web API ===================== */

function doGet() {
  return json_({ ok: true, service: 'TVS Complaint Tracker' });
}

function doPost(e) {
  try {
    const body = e && e.postData && e.postData.contents;
    if (!body || body.length > 5000) return json_({ ok: false, code: 'BAD_REQUEST' });
    let req;
    try { req = JSON.parse(body); } catch (err) { return json_({ ok: false, code: 'BAD_REQUEST' }); }
    return json_(handle_(req || {}));
  } catch (err) {
    console.error(err && err.stack || err);
    return json_({ ok: false, code: 'SERVER' });   // never send internal details to the page
  }
}

function handle_(req) {
  if (req.action === 'login') return locked_(function () { return login_(req); });
  if (req.action === 'register') return locked_(function () { return register_(req); });

  if (req.action === 'dashboard') return dashboard_(req);

  const dealer = dealerByToken_(req.token);
  if (!dealer) return { ok: false, code: 'BAD_TOKEN' };

  if (req.action === 'init') {
    return {
      ok: true,
      dealer: { name: dealer.name, types: dealer.types },
      noteMax: NOTE_MAX,
      problems: problems_(),
      open: readComplaints_().filter(function (c) { return c.dealerCode === dealer.code && isOpen_(c); }).map(publicView_)
    };
  }

  const actions = { open: openComplaint_, close: closeComplaint_, reopen: reopenComplaint_ };
  if (!Object.prototype.hasOwnProperty.call(actions, req.action)) return { ok: false, code: 'BAD_REQUEST' };

  return locked_(function () { return actions[req.action](req, dealer); });
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: 'BUSY' };
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

/* ===================== Login: Dealer Code + PIN ===================== */

/** A dealer asks for a login. It does nothing until the manager sets Approve = Yes. */
function register_(req) {
  const dealer = dealerByCode_(req.code);
  if (!dealer) return { ok: false, code: 'BAD_CODE' };
  const phone = cleanPhone_(req.phone);
  if (!phone) return { ok: false, code: 'BAD_PHONE' };
  if (!goodPin_(req.pin)) return { ok: false, code: 'WEAK_PIN' };

  const sh = loginSheet_();
  const pending = loginRows_().filter(function (l) { return l.approve === 'PENDING'; });
  const own = pending.filter(function (l) { return l.code === dealer.code; });
  const same = own.filter(function (l) { return l.phone === phone; })[0];   // asking again replaces the old request
  if (!same && (own.length >= MAX_PENDING || pending.length >= MAX_PENDING_TOTAL)) return { ok: false, code: 'TOO_MANY' };

  const row = same ? same.row : sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  const salt = Utilities.getUuid();
  const check = !dealer.phone ? 'No phone in Dealers tab' : dealer.phone === phone ? 'Same as Dealers tab' : 'DIFFERENT';
  const range = sh.getRange(row, 1, 1, LOGIN_HEADERS.length);
  range.setNumberFormats([['yyyy-mm-dd hh:mm', '@', '@', '@', '@', '@', 'yyyy-mm-dd hh:mm', '@', '@']]);
  range.setValues([[new Date(), dealer.code, dealer.name, phone, check, 'Pending', '', salt, pinHash_(dealer.code, salt, req.pin)]]);
  return { ok: true };
}

function login_(req) {
  const dealer = dealerByCode_(req.code);
  const pin = String(req.pin || '');
  if (!dealer || !/^\d{6}$/.test(pin)) return { ok: false, code: 'BAD_LOGIN' };

  const cache = CacheService.getScriptCache();
  const key = 'wrong:' + dealer.code;
  const wrong = Number(cache.get(key)) || 0;
  if (wrong >= MAX_WRONG_PINS) return { ok: false, code: 'LOCKED' };

  const sh = loginSheet_();
  const match = loginRows_().filter(function (l) {
    return l.code === dealer.code && l.approve !== 'NO' && l.hash && l.hash === pinHash_(dealer.code, l.salt, pin);
  });
  const ok = match.filter(function (l) { return l.approve === 'YES'; })[0];
  if (!ok) {
    if (match.length) return { ok: false, code: 'PENDING' };
    cache.put(key, String(wrong + 1), LOCK_MINUTES * 60);
    return { ok: false, code: 'BAD_LOGIN' };
  }
  cache.remove(key);
  sh.getRange(ok.row, L.last).setValue(new Date());

  // After login the phone uses the same token as the private link, so "Replace link" also logs phones out.
  let token = dealer.token;
  if (!token) {
    token = newToken_();
    sheet_(SH.dealers).getRange(dealer.row, D.token, 1, 2).setNumberFormat('@').setValues([[token, link_(baseUrl_(), token)]]);
  }
  return { ok: true, token: token };
}

function dealerByCode_(code) {
  const want = String(code || '').trim().toUpperCase();
  if (!want || want.length > 40) return null;
  const rows = readRows_(SH.dealers, DEALER_HEADERS.length);
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i], own = String(r[D.code - 1]).trim();
    if (own.toUpperCase() !== want) continue;
    if (!isActive_(r[D.active - 1])) return null;
    return { row: i + 2, code: own, name: String(r[D.name - 1]).trim(), token: String(r[D.token - 1]).trim(), phone: cleanPhone_(r[D.phone - 1]) };
  }
  return null;
}

function loginRows_() {
  return readRows_(SH.logins, LOGIN_HEADERS.length).map(function (r, i) {
    return {
      row: i + 2, code: String(r[L.code - 1]).trim(), phone: String(r[L.phone - 1]),
      approve: String(r[L.approve - 1]).trim().toUpperCase() || 'PENDING',
      salt: String(r[L.salt - 1]), hash: String(r[L.hash - 1])
    };
  }).filter(function (l) { return l.code; });
}

/** Creates the Logins tab when it is missing, so an older Sheet works without running setup again. */
function loginSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SH.logins) || setupLogins_(ss);
}

function setupLogins_(ss) {
  const sh = ensureSheet_(ss, SH.logins, LOGIN_HEADERS);
  sh.getRange('F2:F').setDataValidation(list_(['Pending', 'Yes', 'No']));
  sh.setConditionalFormatRules([
    rule_('=$F2="Pending"', '#fff3d6', sh.getRange('A2:G')),
    rule_('=$E2="DIFFERENT"', '#f8d0cd', sh.getRange('E2:E'))
  ]);
  widths_(sh, [130, 100, 220, 110, 170, 90, 130]);
  sh.hideColumns(L.salt, 2);
  return sh;
}

/** The PIN is never saved. The key is kept outside the Sheet, so people who see the Sheet cannot work the PIN out. */
function pinHash_(code, salt, pin) {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('PIN_KEY');
  if (!key) { key = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('PIN_KEY', key); }
  return Utilities.base64Encode(Utilities.computeHmacSha256Signature(code + '|' + salt + '|' + pin, key));
}

function goodPin_(pin) {
  return typeof pin === 'string' && /^\d{6}$/.test(pin) && !/^(\d)\1+$/.test(pin) &&
    '01234567890'.indexOf(pin) < 0 && '09876543210'.indexOf(pin) < 0;
}

/** 077 123 4567, +94771234567 and 771234567 all become 0771234567. */
function cleanPhone_(v) {
  const p = String(v || '').replace(/\D/g, '').replace(/^(0094|94|0)?(?=\d{9}$)/, '0');
  return /^0\d{9}$/.test(p) ? p : '';
}

function baseUrl_() { return String(sheet_(SH.settings).getRange('B2').getValue()).trim(); }

/* ===================== Complaints ===================== */

function openComplaint_(req, dealer) {
  const requestId = String(req.requestId || '');
  if (!/^[A-Za-z0-9-]{8,64}$/.test(requestId)) return { ok: false, code: 'BAD_REQUEST' };

  const all = readComplaints_();

  // The phone may retry after a lost connection: never save the same entry twice.
  const already = all.filter(function (c) { return c.requestId === requestId && c.dealerCode === dealer.code; })[0];
  if (already) return { ok: true, complaint: publicView_(already) };

  const type = req.type;
  if (type !== '2W' && type !== '3W') return { ok: false, code: 'BAD_TYPE' };
  if (dealer.types !== 'Both' && dealer.types !== type) return { ok: false, code: 'BAD_TYPE' };

  const v = cleanVehicle_(req.kind, req.vehicle);
  if (!v) return { ok: false, code: 'BAD_VEHICLE' };

  const today = today_();
  const received = isoDate_(req.received);
  if (!received || received > today || daysBetween_(received, today) > MAX_BACKDATE_DAYS) {
    return { ok: false, code: 'BAD_DATE' };
  }

  const allowed = problems_().filter(function (p) { return p.types === 'Both' || p.types === type; })
    .map(function (p) { return p.en; });
  const wanted = Array.isArray(req.problems) ? req.problems.map(String) : [];
  const chosen = allowed.filter(function (p) { return wanted.indexOf(p) >= 0; });
  if (!chosen.length || chosen.length !== wanted.length) return { ok: false, code: 'BAD_PROBLEM' };

  if (req.force !== true) {
    const dup = all.filter(function (c) { return isOpen_(c) && sameVehicle_(c, v); });
    if (dup.length) {
      const own = dup.filter(function (c) { return c.dealerCode === dealer.code; })[0];
      const d = own || dup[0];
      // For another dealer's complaint, only say that it exists and since when.
      return { ok: false, code: 'DUPLICATE', duplicate: { own: !!own, received: d.received, problems: own ? d.problems : '' } };
    }
  }

  const sh = sheet_(SH.complaints);
  const row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  const maxId = all.reduce(function (m, c) { return Math.max(m, Number(String(c.id).replace(/\D/g, '')) || 0); }, 0);
  const now = new Date();
  const c = {
    id: 'C' + ('00000' + (maxId + 1)).slice(-Math.max(5, String(maxId + 1).length)),
    dealerCode: dealer.code, dealerName: dealer.name, type: type, kind: v.kind, vehicle: v.value,
    problems: chosen.join(', '), note: cleanNote_(req.note), received: received, solved: '',
    requestId: requestId
  };
  const range = sh.getRange(row, 1, 1, COMPLAINT_HEADERS.length);
  range.setNumberFormats([COMPLAINT_FORMATS]);   // first, so numbers like 12-3456 are not turned into dates
  range.setValues([[
    c.id, c.dealerCode, c.dealerName, c.type, c.kind, c.vehicle, c.problems, c.note,
    toDate_(received), '', statusFormula_(row), daysFormula_(row), now, '', requestId
  ]]);
  return { ok: true, complaint: publicView_(c) };
}

function closeComplaint_(req, dealer) {
  const c = ownComplaint_(req.id, dealer);
  if (!c) return { ok: false, code: 'NOT_FOUND' };
  if (!isOpen_(c)) return { ok: true, id: c.id };   // retry after a lost connection
  const solved = isoDate_(req.solved);
  if (!solved || solved > today_() || solved < c.received) return { ok: false, code: 'BAD_DATE' };
  const sh = sheet_(SH.complaints);
  sh.getRange(c.row, C.solved).setValue(toDate_(solved));
  sh.getRange(c.row, C.closedAt).setValue(new Date());
  return { ok: true, id: c.id };
}

function reopenComplaint_(req, dealer) {
  const c = ownComplaint_(req.id, dealer);
  if (!c) return { ok: false, code: 'NOT_FOUND' };
  if (!isOpen_(c)) {
    const age = c.closedAt instanceof Date ? Date.now() - c.closedAt.getTime() : Infinity;
    if (age > UNDO_MINUTES * 60000) return { ok: false, code: 'TOO_LATE' };
    const sh = sheet_(SH.complaints);
    sh.getRange(c.row, C.solved).clearContent();
    sh.getRange(c.row, C.closedAt).clearContent();
    c.solved = '';
  }
  return { ok: true, complaint: publicView_(c) };
}

/* ===================== Manager dashboard (read only) ===================== */

const MANAGER_TOKEN = 'Manager token (secret)', MANAGER_LINK = 'Manager link (secret)';

/** Manager tokens start with "m" and dealer tokens with "t", so one can never be used as the other. */
function dashboard_(req) {
  const token = req.token;
  if (typeof token !== 'string' || !/^m[0-9a-f]{64}$/.test(token) || setting_(MANAGER_TOKEN) !== token) return { ok: false, code: 'BAD_TOKEN' };
  return {
    ok: true,
    today: today_(),
    dealers: readRows_(SH.dealers, DEALER_HEADERS.length)
      .filter(function (r) { return String(r[D.code - 1]).trim(); })
      .map(function (r) { return [String(r[D.code - 1]).trim(), String(r[D.name - 1]).trim(), isActive_(r[D.active - 1])]; }),
    problems: problems_().map(function (p) { return { en: p.en, si: p.si }; }),
    // [dealer code, 2W/3W, problems, received, solved, ID, vehicle]. Vehicle numbers are sent only while open.
    rows: readComplaints_().map(function (c) {
      return [c.dealerCode, c.type, c.problems, c.received, c.solved, c.id, isOpen_(c) ? c.vehicle : ''];
    })
  };
}

function setting_(name) {
  const row = readRows_(SH.settings, 2).filter(function (r) { return String(r[0]).trim() === name; })[0];
  return row ? String(row[1]).trim() : '';
}

function saveSetting_(name, value) {
  const sh = sheet_(SH.settings);
  const rows = readRows_(SH.settings, 2);
  let i = rows.map(function (r) { return String(r[0]).trim(); }).indexOf(name);
  if (i < 0) i = rows.length;
  sh.getRange(i + 2, 1, 1, 2).setNumberFormat('@').setValues([[name, value]]);
}

function createManagerLink() {
  const old = setting_(MANAGER_TOKEN);
  writeManagerLink_(old || newToken_('m'), old ? 'The manager link has not changed.' : 'The manager link is ready.');
}

function replaceManagerLink() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Replace the manager link? The old link will stop working.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  writeManagerLink_(newToken_('m'), 'The new manager link is ready.');
}

function writeManagerLink_(token, message) {
  const base = baseUrl_().replace(/[#?].*$/, '').replace(/[^\/]*$/, '');
  saveSetting_(MANAGER_TOKEN, token);
  saveSetting_(MANAGER_LINK, base + 'dashboard.html#' + token);
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sheet_(SH.settings));
  SpreadsheetApp.getUi().alert(message + ' Copy "' + MANAGER_LINK + '" from the Settings tab and send it only to the manager.');
}

/* ===================== Data helpers ===================== */

function dealerByToken_(token) {
  if (typeof token !== 'string' || !/^t[0-9a-f]{64}$/.test(token)) return null;
  const rows = readRows_(SH.dealers, DEALER_HEADERS.length);
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[D.token - 1]) !== token) continue;
    const code = String(r[D.code - 1]).trim();
    if (!code || !isActive_(r[D.active - 1])) return null;
    return { code: code, name: String(r[D.name - 1]).trim(), types: normTypes_(r[D.types - 1]) };
  }
  return null;
}

function isActive_(v) {
  return !(v === false || /^(no|n|false|0)$/i.test(String(v).trim()));   // empty = active
}

function normTypes_(v) {
  const s = String(v).trim().toUpperCase();
  return s === '2W' || s === '3W' ? s : 'Both';
}

function problems_() {
  return readRows_(SH.problems, 4)
    .filter(function (r) { return String(r[0]).trim(); })
    .map(function (r) { return { en: String(r[0]).trim(), si: String(r[1]).trim(), types: normTypes_(r[2]), ta: String(r[3]).trim() }; });
}

function readRows_(name, width) {
  const sh = sheet_(name);
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, width).getValues() : [];
}

function readComplaints_() {
  return readRows_(SH.complaints, COMPLAINT_HEADERS.length).map(function (r, i) {
    return {
      row: i + 2,
      id: String(r[C.id - 1]),
      dealerCode: String(r[C.dealerCode - 1]).trim(),
      type: String(r[C.type - 1]),
      kind: String(r[C.kind - 1]),
      vehicle: String(r[C.vehicle - 1]),
      problems: String(r[C.problems - 1]),
      note: String(r[C.note - 1]),
      received: cellToIso_(r[C.received - 1]),
      solved: r[C.solved - 1] === '' ? '' : (cellToIso_(r[C.solved - 1]) || 'x'),
      closedAt: r[C.closedAt - 1],
      requestId: String(r[C.requestId - 1])
    };
  }).filter(function (c) { return c.id; });
}

function isOpen_(c) { return !c.solved; }

function ownComplaint_(id, dealer) {
  return readComplaints_().filter(function (c) { return c.id === String(id) && c.dealerCode === dealer.code; })[0] || null;
}

function publicView_(c) {
  return { id: c.id, type: c.type, kind: c.kind, vehicle: c.vehicle, problems: c.problems, note: c.note, received: c.received };
}

/** Returns {kind, value} in one standard form, or null. The page has the same rules. */
function cleanVehicle_(kind, raw) {
  let s = String(raw || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (kind === 'Frame') {
    s = s.replace(/[OQ]/g, '0').replace(/I/g, '1');   // frame numbers never contain I, O or Q
    return s.length === 17 || s.length === 6 ? { kind: 'Frame', value: s } : null;
  }
  if (kind !== 'Bike') return null;
  // Drop the province so "WP BCD-1234" and "BCD-1234" are the same vehicle.
  s = s.replace(/^(WP|CP|SP|NP|EP|NW|NC|UP|SG)(?=[A-Z]{2,3}\d{4}$)/, '');
  const m = s.match(/^([A-Z]{2,3}|\d{1,3}(?:SRI|SHRI)?)(\d{4})$/);
  return m ? { kind: 'Bike', value: m[1] + '-' + m[2] } : null;
}

/** a = saved complaint, b = result of cleanVehicle_. A 6-digit frame entry matches the end of a full one. */
function sameVehicle_(a, b) {
  if (a.kind !== b.kind) return false;
  if (a.kind === 'Frame' && a.vehicle.length !== b.value.length) return a.vehicle.slice(-6) === b.value.slice(-6);
  return a.vehicle === b.value;
}

function cleanNote_(s) {
  // Remove a leading = + - @ ' so a note can never become a Sheet formula.
  return String(s || '').replace(/\s+/g, ' ').trim().replace(/^[=+\-@'\s]+/, '').slice(0, NOTE_MAX);
}

/* Dates: "yyyy-MM-dd" text everywhere in code, real dates in the Sheet. */
function today_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'); }
function toDate_(iso) { return Utilities.parseDate(iso, TZ, 'yyyy-MM-dd'); }
function cellToIso_(v) {
  return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : isoDate_(String(v).trim());
}
function isoDate_(s) {
  if (typeof s !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(s)) return '';
  const d = new Date(s + 'T00:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s ? s : '';
}
function daysBetween_(a, b) { return Math.round((Date.parse(b) - Date.parse(a)) / 86400000); }

function statusFormula_(r) { return '=IF(J' + r + '="","Open","Closed")'; }
function daysFormula_(r) { return '=IF(J' + r + '="",TODAY(),J' + r + ')-I' + r; }

function sheet_(name) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Missing tab: ' + name + '. Run the menu TVS Complaints > 1. Set up this Sheet.');
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ===================== Sheet menu ===================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('TVS Complaints')
    .addItem('1. Set up this Sheet', 'setup')
    .addItem('2. Create dealer links', 'createDealerLinks')
    .addItem('3. Create manager link', 'createManagerLink')
    .addSeparator()
    .addItem('Replace link of selected dealer', 'replaceSelectedLink')
    .addItem('Replace manager link', 'replaceManagerLink')
    .addItem('Rebuild Summary', 'rebuildSummary')
    .addToUi();
}

/** Safe to run again: it never deletes complaints, dealers or problem types. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);

  const dealers = ensureSheet_(ss, SH.dealers, DEALER_HEADERS);
  dealers.getRange('A2:G').setNumberFormat('@');
  dealers.getRange('C2:C').setDataValidation(list_(['Both', '2W', '3W']));
  dealers.getRange('D2:D').setDataValidation(list_(['Yes', 'No']));
  widths_(dealers, [110, 240, 110, 70, 140, 420, 110]);

  setupLogins_(ss);

  const isNew = !ss.getSheetByName(SH.problems);
  const problems = ensureSheet_(ss, SH.problems, ['Problem (English)', 'Problem (Sinhala)', '2W / 3W / Both', 'Problem (Tamil)']);
  if (isNew) {
    problems.getRange(2, 1, DEFAULT_PROBLEMS.length, 4).setValues(DEFAULT_PROBLEMS);
  } else {
    // A Sheet from before Tamil was added: fill only the empty Tamil names we know.
    readRows_(SH.problems, 4).forEach(function (r, i) {
      const known = DEFAULT_PROBLEMS.filter(function (p) { return p[0] === String(r[0]).trim(); })[0];
      if (known && !r[3]) problems.getRange(i + 2, 4).setValue(known[3]);
    });
  }
  problems.getRange('C2:C').setDataValidation(list_(['Both', '2W', '3W']));
  widths_(problems, [180, 180, 130, 180]);

  const settings = ensureSheet_(ss, SH.settings, ['Setting', 'Value']);
  if (!settings.getRange('A2').getValue()) {
    settings.getRange('A2:B2').setValues([['Dealer page URL', 'https://tvslanka-dms.github.io/TVS-Complaint-Tracker/']]);
  }
  widths_(settings, [160, 460]);

  const comp = ensureSheet_(ss, SH.complaints, COMPLAINT_HEADERS);
  widths_(comp, [70, 95, 180, 60, 95, 165, 200, 180, 105, 105, 75, 60, 150, 150, 80]);
  comp.hideColumns(C.requestId);
  comp.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=AND($K2="Open",$L2>' + OVERDUE_DAYS + ')')
      .setBackground('#f8d0cd').setRanges([comp.getRange('A2:N')]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied('=$K2="Closed"')
      .setFontColor('#6b7280').setRanges([comp.getRange('A2:N')]).build()
  ]);

  const over = ensureSheet_(ss, SH.overdue, COMPLAINT_HEADERS.slice(0, 12));
  over.getRange('A2').setFormula(
    '=IFERROR(SORT(FILTER(Complaints!A2:L,Complaints!K2:K="Open",Complaints!L2:L>' + OVERDUE_DAYS + '),12,FALSE),"None")');
  over.getRange('I2:J').setNumberFormat('yyyy-mm-dd');
  over.getRange('L2:L').setNumberFormat('0').setFontWeight('bold').setFontColor('#b42318');
  widths_(over, [70, 95, 180, 60, 95, 165, 200, 180, 105, 105, 75, 60]);

  rebuildSummary();

  // Tab order, and remove the empty default tab.
  [SH.summary, SH.overdue, SH.complaints, SH.dealers, SH.logins, SH.problems, SH.settings].forEach(function (name, i) {
    ss.setActiveSheet(ss.getSheetByName(name));
    ss.moveActiveSheet(i + 1);
  });
  const blank = ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0) ss.deleteSheet(blank);
  ss.setActiveSheet(ss.getSheetByName(SH.dealers));
  ss.toast('Setup is complete. Now fill the Dealers tab.', 'TVS Complaints', 8);
}

/** Creates a token and link for every dealer that has none. Existing links do not change. */
function createDealerLinks() {
  const ui = SpreadsheetApp.getUi();
  const base = baseUrl_();
  if (!/^https:\/\/\S+$/.test(base)) {
    ui.alert('Type the dealer page URL in the Settings tab first (cell B2).');
    return;
  }
  const sh = sheet_(SH.dealers);
  const rows = readRows_(SH.dealers, DEALER_HEADERS.length);
  const seen = {};
  for (let i = 0; i < rows.length; i++) {
    const code = String(rows[i][D.code - 1]).trim();
    if (!code) continue;
    if (seen[code]) { ui.alert('Dealer Code "' + code + '" is used twice. Every dealer needs a different code.'); return; }
    seen[code] = true;
  }
  let made = 0;
  rows.forEach(function (r, i) {
    if (!String(r[D.code - 1]).trim()) return;
    let token = String(r[D.token - 1]).trim();
    if (!token) { token = newToken_(); made++; }
    sh.getRange(i + 2, D.token, 1, 2).setNumberFormat('@').setValues([[token, link_(base, token)]]);
  });
  rebuildSummary();
  ui.alert(made + ' new link(s) created. Send each dealer only their own link.');
}

/** Use when a link was lost or shared with the wrong person. The old link stops at once. */
function replaceSelectedLink() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const row = sh.getActiveRange() ? sh.getActiveRange().getRow() : 0;
  const code = sh.getName() === SH.dealers && row > 1 ? String(sh.getRange(row, D.code).getValue()).trim() : '';
  if (!code) { ui.alert('Click the dealer\'s row in the Dealers tab first.'); return; }
  const name = sh.getRange(row, D.name).getValue();
  if (ui.alert('Replace the link of ' + name + '? The old link stops working and phones that are logged in must log in again.', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const token = newToken_();
  const base = baseUrl_();
  sh.getRange(row, D.token, 1, 2).setNumberFormat('@').setValues([[token, link_(base, token)]]);
}

// The token is after "#", so the browser never sends it to GitHub.
function link_(base, token) { return base.replace(/[#?].*$/, '') + '#' + token; }
function newToken_(kind) { return (kind || 't') + (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }

function rebuildSummary() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SH.summary) || ss.insertSheet(SH.summary);
  sh.clear();
  sh.clearConditionalFormatRules();

  const dealerRows = [];
  readRows_(SH.dealers, 1).forEach(function (r, i) { if (String(r[0]).trim()) dealerRows.push(i + 2); });
  const need = 11 + dealerRows.length;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());

  sh.getRange('A1').setValue('TVS Complaint Summary').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('Days = solved date - received date. If still open, today - received date.').setFontColor('#6b7280');

  sh.getRange('A4:G4').setValues([['Vehicle', 'Open', 'Closed', 'Total', 'Open > ' + OVERDUE_DAYS + ' days', 'Avg days (all)', 'Avg days (solved)']]);
  sh.getRange('A5:G7').setValues([5, 6, 7].map(function (r) { return summaryTypeRow_(r); }));

  sh.getRange('A10:J10').setValues([['Dealer Code', 'Dealer Name', '2W Open', '2W Closed', '3W Open', '3W Closed', 'Total',
    'Open > ' + OVERDUE_DAYS + ' days', 'Avg days (all)', 'Avg days (solved)']]);
  sh.getRange('A9').setValue('By dealer').setFontWeight('bold').setFontSize(12);
  if (dealerRows.length) {
    sh.getRange(11, 1, dealerRows.length, 10).setValues(dealerRows.map(function (dr, i) { return summaryDealerRow_(11 + i, dr); }));
    sh.getRange(11, 3, dealerRows.length, 6).setNumberFormat('0');
    sh.getRange(11, 9, dealerRows.length, 2).setNumberFormat('0.0').setHorizontalAlignment('right');
    sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThan(0).setBackground('#f8d0cd').setFontColor('#b42318').setBold(true)
      .setRanges([sh.getRange('E5:E7'), sh.getRange(11, 8, dealerRows.length, 1)]).build()]);
  }
  sh.getRange('F5:G7').setNumberFormat('0.0').setHorizontalAlignment('right');
  head_(sh.getRange('A4:G4'));
  head_(sh.getRange('A10:J10'));
  sh.getRange('A7:G7').setFontWeight('bold');
  widths_(sh, [110, 220, 85, 90, 105, 105, 125, 115, 110, 130]);
}

function summaryTypeRow_(r) {
  const isTotal = r === 7;
  const t = isTotal ? '' : 'Complaints!$D:$D,$A' + r + ',';
  const all = isTotal ? 'AVERAGE(Complaints!$L$2:$L)' : 'AVERAGEIFS(Complaints!$L:$L,Complaints!$D:$D,$A' + r + ')';
  return [
    isTotal ? 'Total' : (r === 5 ? '2W' : '3W'),
    '=COUNTIFS(' + t + 'Complaints!$K:$K,"Open")',
    '=COUNTIFS(' + t + 'Complaints!$K:$K,"Closed")',
    '=B' + r + '+C' + r,
    '=COUNTIFS(' + t + 'Complaints!$K:$K,"Open",Complaints!$L:$L,">' + OVERDUE_DAYS + '")',
    '=IFERROR(' + all + ',"-")',
    '=IFERROR(AVERAGEIFS(Complaints!$L:$L,' + t + 'Complaints!$K:$K,"Closed"),"-")'
  ];
}

function summaryDealerRow_(r, dealerRow) {
  const d = 'Complaints!$B:$B,$A' + r;
  const n = function (type, status) {
    return '=COUNTIFS(' + d + ',Complaints!$D:$D,"' + type + '",Complaints!$K:$K,"' + status + '")';
  };
  return [
    '=INDEX(Dealers!$A:$A,' + dealerRow + ')',
    '=INDEX(Dealers!$B:$B,' + dealerRow + ')',
    n('2W', 'Open'), n('2W', 'Closed'), n('3W', 'Open'), n('3W', 'Closed'),
    '=SUM(C' + r + ':F' + r + ')',
    '=COUNTIFS(' + d + ',Complaints!$K:$K,"Open",Complaints!$L:$L,">' + OVERDUE_DAYS + '")',
    '=IFERROR(AVERAGEIFS(Complaints!$L:$L,' + d + '),"-")',
    '=IFERROR(AVERAGEIFS(Complaints!$L:$L,' + d + ',Complaints!$K:$K,"Closed"),"-")'
  ];
}

function ensureSheet_(ss, name, headers) {
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const r = sh.getRange(1, 1, 1, headers.length);
  r.setValues([headers]);
  head_(r);
  sh.setFrozenRows(1);
  return sh;
}
function rule_(formula, color, range) { return SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(color).setRanges([range]).build(); }
function head_(range) { range.setBackground('#003486').setFontColor('#ffffff').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle'); }
function widths_(sh, w) { w.forEach(function (px, i) { sh.setColumnWidth(i + 1, px); }); }
function list_(values) { return SpreadsheetApp.newDataValidation().requireValueInList(values, true).setAllowInvalid(false).build(); }
