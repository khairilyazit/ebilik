/**
 * ============================================================================
 * e-Bilik — Backend Google Sheets (Google Apps Script Web App)
 * ============================================================================
 * Tujuan:
 * Bertindak sebagai pelayan API (Backend) dan pangkalan data automatik di dalam
 * Google Sheets untuk aplikasi web e-Bilik yang dihoskan sendiri (self-hosted).
 *
 * Ciri-ciri Utama:
 * 1. Penjanaan 4 tab helaian automatik (Rooms, Bookings, Users, AuditLog).
 * 2. Kawalan serentak (LockService) bagi mengelakkan pertindihan tempahan.
 * 3. Penulisan pukal (batch write) pantas untuk siri tempahan berulang.
 * 4. Keselamatan kata laluan (salted SHA-256 berulang) & had cubaan (CacheService).
 * 5. Penghantaran notifikasi e-mel HTML automatik (MailApp) di luar kunci.
 * ============================================================================
 */

// ==========================================
// 1. PEMBOLEHUBAH & TETAPAN BOLEH LARAS
// ==========================================
const TZ = 'Asia/Kuala_Lumpur';
const SUPER_ADMIN_EMAIL = 'superadmin@example.com'; // Tukar kepada e-mel sebenar anda sebelum jalankan setupSuperAdmin()
const SYSTEM_NAME = 'e-Bilik — Sistem Tempahan Bilik Mesyuarat';

// Waktu operasi (dalam minit dari tengah malam: 8*60 = 08:00, 18*60 = 18:00)
const OPEN_MIN = 8 * 60;
const CLOSE_MIN = 18 * 60;

// Had kapasiti bilik dan had maksimum sesi berulang
const MIN_ROOM_CAPACITY = 2;
const MAX_ROOM_CAPACITY = 200;
const MAX_RECURRING_SESSIONS = 52;

// Tetapan keselamatan akaun, sesi, dan masa menunggu kunci (ms)
const LEGACY_PASSWORD_SALT = 'eBilik_GS_Salt_v1_2026'; // Hanya untuk mengesahkan hash versi lama
const HASH_ITERATIONS = 1000; // Boleh dikurangkan jika log masuk perlahan (hash sedia ada kekal sah)
const MAX_SESSIONS = 5; // Bilangan maksimum peranti serentak bagi setiap akaun
const TOKEN_TTL_MS = 7 * 24 * 60 * 60 * 1000; // Tempoh sah sesi log masuk (7 hari)
const LOCK_WAIT_MS = 30000; // Masa maksimum menunggu giliran kunci Google Sheets (30 saat)

// Prestasi: log masa (ms) ke Execution Log apabila true; biarkan false di produksi
const PERF_DEBUG = false;
// Cache penanda helaian sudah wujud (elak 4 panggilan getSheetByName setiap permintaan)
const INIT_CACHE_KEY = 'ebilik_sheets_ready_v2';
const INIT_CACHE_TTL_SEC = 6 * 60 * 60;
// Bilangan rekod log audit terkini yang dihantar ke Dashboard Pentadbir
const AUDIT_INIT_LIMIT = 500;

// Kata laluan sementara yang dijana untuk akaun baharu ciptaan pentadbir
const TEMP_PASSWORD_CHARS = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
const TEMP_PASSWORD_LENGTH = 12;

// Skema lajur bagi setiap tab dalam Google Sheets (jangan ubah susunan lajur secara manual di Sheet)
const SHEETS_SCHEMA = {
  Rooms: ['id', 'name', 'location', 'capacity', 'status', 'facilities', 'created_at'],
  Bookings: ['id', 'room_id', 'date', 'start_time', 'end_time', 'title', 'organizer', 'dept', 'attendees', 'notes', 'status', 'created_by', 'series_id', 'created_at'],
  Users: ['id', 'name', 'email', 'password_hash', 'dept', 'role', 'status', 'token', 'token_expiry', 'created_at', 'must_change_password'],
  AuditLog: ['id', 'timestamp', 'actor', 'action', 'booking_id', 'detail']
};

// ==========================================
// 2. FUNGSI PERSEDIAAN AWAL (JALANKAN MANUAL)
// ==========================================

/**
 * Jalankan fungsi ini SEKALI di editor Apps Script (pilih testEmailPermission -> klik Run)
 * untuk meluluskan kebenaran penghantaran e-mel (MailApp).
 */
function testEmailPermission() {
  const baki = MailApp.getRemainingDailyQuota();
  Logger.log('Kebenaran e-mel aktif. Baki kuota harian Google MailApp: ' + baki + ' e-mel.');
}

/**
 * Jalankan fungsi ini di editor Apps Script (pilih setupSuperAdmin -> klik Run)
 * untuk mencipta akaun Super Admin pertama atau menetapkan semula kata laluannya.
 * Kata laluan sementara akan dipaparkan di dalam Execution Log.
 */
function setupSuperAdmin() {
  initSheetsIfNeeded_();
  const password = generateTempPassword_();
  withWriteLock_(() => {
    const email = SUPER_ADMIN_EMAIL.trim().toLowerCase();
    const user = findUserByEmail_(email);
    if (user) {
      updateRowCells_('Users', user._rowIndex, {
        password_hash: hashPassword_(password),
        role: 'super_admin',
        status: 'active',
        token: '',
        token_expiry: '',
        must_change_password: '1'
      });
    } else {
      appendRowAsText_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users'), [
        Utilities.getUuid(),
        'Super Pentadbir',
        email,
        hashPassword_(password),
        'Pentadbiran Sistem',
        'super_admin',
        'active',
        '',
        '',
        new Date().toISOString(),
        '1'
      ]);
    }
  });
  Logger.log('Super Admin: ' + SUPER_ADMIN_EMAIL + ' | Kata laluan sementara: ' + password + ' (wajib tukar semasa log masuk pertama)');
}

// ==========================================
// 3. PINTU MASUK API WEB APP (GET & POST)
// ==========================================

/**
 * Mengendalikan permintaan GET (berguna untuk menguji sama ada URL Web App aktif di pelayar).
 */
function doGet(e) {
  beginRequest_('GET');
  try {
    initSheetsIfNeeded_();
    perfMark_('initSheets');
    return jsonResponse_({
      ok: true,
      service: 'e-Bilik Google Sheets API (Email Enabled)',
      timestamp: new Date().toISOString()
    });
  } finally {
    perfDump_();
  }
}

/**
 * Mengendalikan semua permintaan POST dari aplikasi frontend yang dihoskan sendiri.
 */
function doPost(e) {
  beginRequest_('POST');
  try {
    initSheetsIfNeeded_();
    perfMark_('initSheets');
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = String(body.action || '');
    const token = String(body.token || '');
    let result;

    switch (action) {
      // Operasi bacaan & pengesahan asas
      case 'getInitData':
        result = handleGetInitData_(getUserByToken_(token));
        break;
      case 'login':
        result = handleLogin_(body);
        break;
      case 'signup':
        result = handleSignup_(body);
        break;
      case 'logout':
        result = withWriteLock_(() => handleLogout_(token));
        break;
      case 'changePassword':
        result = handleChangePassword_(token, body);
        break;
      case 'forgotPassword':
        result = handleForgotPassword_(body);
        break;
      case 'resetPassword':
        result = handleResetPassword_(body);
        break;

      // Operasi penulisan berautentikasi: menyemak status/peranan pengguna terkini DI DALAM kunci
      case 'createBooking':
        result = withAuthWriteLock_(token, actor => handleCreateBooking_(actor, body));
        break;
      case 'createBookingSeries':
        result = withAuthWriteLock_(token, actor => handleCreateBookingSeries_(actor, body));
        break;
      case 'setBookingStatus':
        result = withAuthWriteLock_(token, actor => handleSetBookingStatus_(actor, body));
        break;
      case 'cancelMyBooking':
        result = withAuthWriteLock_(token, actor => handleCancelMyBooking_(actor, body));
        break;
      case 'deleteBooking':
        result = withAuthWriteLock_(token, actor => handleDeleteBooking_(actor, body));
        break;
      case 'cancelBookingSeries':
        result = withAuthWriteLock_(token, actor => handleCancelBookingSeries_(actor, body));
        break;
      case 'deleteBookingSeries':
        result = withAuthWriteLock_(token, actor => handleDeleteBookingSeries_(actor, body));
        break;
      case 'saveRoom':
        result = withAuthWriteLock_(token, actor => handleSaveRoom_(actor, body));
        break;
      case 'toggleRoomStatus':
        result = withAuthWriteLock_(token, actor => handleToggleRoomStatus_(actor, body));
        break;
      case 'deleteRoom':
        result = withAuthWriteLock_(token, actor => handleDeleteRoom_(actor, body));
        break;
      case 'adminCreateUser':
        result = handleAdminCreateUser_(token, body);
        break;
      case 'setAccount':
        result = withAuthWriteLock_(token, actor => handleSetAccount_(actor, body));
        break;

      default:
        result = { ok: false, error: 'Tindakan API tidak dikenali: ' + action };
    }
    perfMark_('handle:' + action);
    return jsonResponse_(result);
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  } finally {
    perfDump_();
  }
}

// ==========================================
// 4. INISIALISASI HELAIAN & KUNCI SERENTAK
// ==========================================

/**
 * Menyemak sama ada keempat-empat tab wujud dan baris header sepadan dengan skema.
 * Jika sudah lengkap, fungsi keluar serta-merta tanpa memegang kunci.
 * Jika ada tab yang belum wujud atau lajur baharu belum ditambah (contoh: must_change_password),
 * ia memperoleh kunci dan membina/mengemas kini tab berserta bilik contoh.
 */
function initSheetsIfNeeded_() {
  const cache = CacheService.getScriptCache();
  if (cache.get(INIT_CACHE_KEY) === '1') return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = Object.keys(SHEETS_SCHEMA);
  const sheetsByName = {};
  let needsSetup = false;
  let needsHeaderFix = false;

  sheetNames.forEach(name => {
    const sh = ss.getSheetByName(name);
    sheetsByName[name] = sh || null;
    if (!sh) {
      needsSetup = true;
      return;
    }
    const headers = SHEETS_SCHEMA[name];
    const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
    if (headers.some((h, i) => String(current[i] || '') !== h)) needsHeaderFix = true;
  });

  if (!needsSetup && !needsHeaderFix) {
    cache.put(INIT_CACHE_KEY, '1', INIT_CACHE_TTL_SEC);
    return;
  }

  withWriteLock_(() => {
    sheetNames.forEach(name => {
      const headers = SHEETS_SCHEMA[name];
      let sh = sheetsByName[name];
      if (!sh) sh = ss.insertSheet(name);
      const current = sh.getRange(1, 1, 1, headers.length).getValues()[0];
      if (headers.some((h, i) => String(current[i] || '') !== h)) {
        sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
        sh.setFrozenRows(1);
      }
    });

    // Cipta 2 bilik contoh sekiranya tab Rooms masih kosong
    const roomsSheet = sheetsByName['Rooms'] || ss.getSheetByName('Rooms');
    if (roomsSheet && roomsSheet.getLastRow() < 2) {
      const nowIso = new Date().toISOString();
      const seedRooms = [
        [Utilities.getUuid(), 'Bilik Mesyuarat Utama', 'Aras 3, Blok A', 24, 'active', JSON.stringify(['Projektor 4K', 'Sidang Video', 'Wi-Fi', 'Papan Putih']), nowIso],
        [Utilities.getUuid(), 'Bilik Perbincangan Seri', 'Aras 2, Blok A', 10, 'active', JSON.stringify(['TV Pintar', 'Wi-Fi', 'Papan Putih']), nowIso]
      ];
      appendRowsAsText_(roomsSheet, seedRooms);
    }
  });
  cache.put(INIT_CACHE_KEY, '1', INIT_CACHE_TTL_SEC);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ==========================================
// 4b. PRESTASI: INSTRUMENTASI & CACHE PER-PERMINTAAN
// ==========================================

let requestTableCache_ = {};
let mailQuotaRemaining_ = null;
let perfState_ = null;

/**
 * Dijalankan di awal setiap doGet/doPost. Keadaan global Apps Script boleh kekal
 * antara permintaan dalam instans yang sama, jadi semua cache mesti ditetapkan semula.
 */
function beginRequest_(label) {
  requestTableCache_ = {};
  mailQuotaRemaining_ = null;
  lockHeld_ = false;
  emailQueue_ = [];
  perfState_ = PERF_DEBUG ? { label: label || '', marks: [], start: Date.now() } : null;
}

function perfMark_(label) {
  if (!perfState_) return;
  perfState_.marks.push({ label: label, t: Date.now() });
}

function perfDump_() {
  if (!perfState_) return;
  const parts = perfState_.marks.map((m, i) => {
    const prev = i === 0 ? perfState_.start : perfState_.marks[i - 1].t;
    return m.label + '=' + (m.t - prev) + 'ms';
  });
  Logger.log('[perf] ' + perfState_.label + ' total=' + (Date.now() - perfState_.start) + 'ms | ' + parts.join(' | '));
  perfState_ = null;
}

function getMailQuota_() {
  if (mailQuotaRemaining_ === null) {
    mailQuotaRemaining_ = MailApp.getRemainingDailyQuota();
  }
  return mailQuotaRemaining_;
}

// Menyimpan giliran e-mel supaya e-mel hanya dihantar selepas kunci Google Sheets dilepaskan
let lockHeld_ = false;
let emailQueue_ = [];

/**
 * Menjalankan operasi penulisan di bawah kunci skrip (ScriptLock).
 * Jika ralat berlaku, barisan e-mel dikosongkan supaya e-mel tidak dihantar bagi transaksi gagal.
 */
function withWriteLock_(fn) {
  if (lockHeld_) {
    return fn();
  }
  const lock = LockService.getScriptLock();
  perfMark_('beforeLock');
  lock.waitLock(LOCK_WAIT_MS);
  perfMark_('lockAcquired');
  lockHeld_ = true;
  let result;
  let pendingEmails = [];
  try {
    result = fn();
    SpreadsheetApp.flush();
    perfMark_('flush');
    pendingEmails = emailQueue_.splice(0);
  } catch (err) {
    emailQueue_ = [];
    throw err;
  } finally {
    lockHeld_ = false;
    lock.releaseLock();
  }
  pendingEmails.forEach(m => sendEmailSafe_(m.options, m.bookingId));
  perfMark_('emailsAfterLock');
  return result;
}

/**
 * Memperoleh kunci terlebih dahulu, kemudian membaca rekod pengguna berdasarkan token.
 * Ini memastikan perubahan peranan atau penyahaktifan akaun berkuat kuasa serta-merta.
 */
function withAuthWriteLock_(token, fn) {
  return withWriteLock_(() => {
    // Bacaan "fresh" penting: pengguna mungkin diubah oleh permintaan lain sebelum kunci diperoleh
    const freshActor = getUserByToken_(token, { fresh: true });
    if (freshActor && String(freshActor.must_change_password) === '1') {
      return {
        ok: false,
        code: 'PASSWORD_CHANGE_REQUIRED',
        error: 'Sila tukar kata laluan sementara anda sebelum meneruskan.'
      };
    }
    return fn(freshActor);
  });
}

// ==========================================
// 5. UTILITI KESELAMATAN, TARIKH & BACA/TULIS
// ==========================================

function sha256Hex_(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8)
    .map(b => ('0' + (b & 0xff).toString(16)).slice(-2))
    .join('');
}

function iteratedHash_(plain, salt, iterations) {
  let h = sha256Hex_(salt + plain);
  for (let i = 1; i < iterations; i++) {
    h = sha256Hex_(h + salt + plain);
  }
  return h;
}

// Format simpanan hash kata laluan: v2$iterasi$salt$hash
function hashPassword_(plain) {
  const salt = Utilities.getUuid().replace(/-/g, '');
  return ['v2', HASH_ITERATIONS, salt, iteratedHash_(String(plain), salt, HASH_ITERATIONS)].join('$');
}

/**
 * Menjana kata laluan sementara rawak (12 aksara) daripada dua UUID.
 * Mengelakkan aksara mengelirukan (0/O, 1/l/I).
 */
function generateTempPassword_() {
  const uuid1 = Utilities.getUuid().replace(/-/g, '');
  const uuid2 = Utilities.getUuid().replace(/-/g, '');
  const hex = uuid1.slice(-12) + uuid2.slice(-12);
  let out = '';
  for (let i = 0; i < TEMP_PASSWORD_LENGTH; i++) {
    const byteVal = parseInt(hex.substr(i * 2, 2), 16) || 0;
    out += TEMP_PASSWORD_CHARS.charAt(byteVal % TEMP_PASSWORD_CHARS.length);
  }
  return out;
}

function verifyPassword_(plain, stored) {
  const parts = String(stored).split('$');
  if (parts[0] === 'v2') {
    return iteratedHash_(String(plain), parts[2], Number(parts[1])) === parts[3];
  }
  return sha256Hex_(LEGACY_PASSWORD_SALT + String(plain)) === String(stored);
}

function rateRead_(key) {
  return String(CacheService.getScriptCache().get(key) || '');
}

// Menyemak bilangan cubaan gagal semasa dalam CacheService (rawRec pilihan untuk elak bacaan cache berganda)
function rateCount_(key, rawRec) {
  const rec = String(rawRec !== undefined ? rawRec : rateRead_(key)).split('|');
  return Number(rec[1]) > Date.now() ? Number(rec[0]) : 0;
}

// Merekodkan cubaan gagal; tempoh sekatan dikira dari cubaan pertama
function rateHit_(key, seconds, rawRec) {
  const cache = CacheService.getScriptCache();
  const rec = String(rawRec !== undefined ? rawRec : rateRead_(key)).split('|');
  const live = Number(rec[1]) > Date.now();
  const count = (live ? Number(rec[0]) : 0) + 1;
  const until = live ? Number(rec[1]) : Date.now() + seconds * 1000;
  cache.put(key, count + '|' + until, Math.max(1, Math.ceil((until - Date.now()) / 1000)));
}

function escapeHtmlServer_(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function normDate_(val) {
  if (!val) return '';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ, 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const d = new Date(s);
  if (!isNaN(d.getTime())) return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
  return s;
}

function normTime_(val) {
  if (!val) return '09:00';
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, TZ, 'HH:mm');
  }
  const s = String(val).trim();
  const m = s.match(/^(\d{1,2}):(\d{2})/);
  if (m) return ('0' + m[1]).slice(-2) + ':' + m[2];
  return '09:00';
}

function timeToMin_(t) {
  const clean = normTime_(t);
  const parts = clean.split(':');
  return Number(parts[0] || 0) * 60 + Number(parts[1] || 0);
}

function todayStr_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
}

function addDaysStr_(dateStr, days) {
  const parts = dateStr.split('-').map(Number);
  const d = new Date(parts[0], parts[1] - 1, parts[2] + days);
  return Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
}

function publicBounds_() {
  const now = new Date();
  const yyyy = Number(Utilities.formatDate(now, TZ, 'yyyy'));
  const mm = Number(Utilities.formatDate(now, TZ, 'MM'));
  const monthStart = yyyy + '-' + ('0' + mm).slice(-2) + '-01';
  const lastDay = new Date(yyyy, mm, 0).getDate();
  const monthEnd = yyyy + '-' + ('0' + mm).slice(-2) + '-' + ('0' + lastDay).slice(-2);
  const today = todayStr_();
  const plus30 = addDaysStr_(today, 30);
  return {
    start: monthStart < today ? monthStart : today,
    end: monthEnd > plus30 ? monthEnd : plus30
  };
}

/**
 * Membaca keseluruhan jadual daripada tab Google Sheets menjadi senarai objek JavaScript.
 * Menyimpan `_rowIndex` sebenar supaya kemas kini atau pemadaman baris tepat pada sasarannya.
 */
function readTable_(sheetName, opts) {
  const fresh = !!(opts && opts.fresh);
  if (!fresh && Object.prototype.hasOwnProperty.call(requestTableCache_, sheetName)) {
    return requestTableCache_[sheetName];
  }
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  let rows = [];
  if (sh && sh.getLastRow() >= 2) {
    const headers = SHEETS_SCHEMA[sheetName];
    const values = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
    rows = values.map((row, idx) => {
      const obj = { _rowIndex: idx + 2 };
      headers.forEach((h, i) => { obj[h] = row[i]; });
      return obj;
    });
  }
  requestTableCache_[sheetName] = rows;
  perfMark_('readTable:' + sheetName + '(' + rows.length + ')');
  return rows;
}

function invalidateTableCache_(sheetName) {
  delete requestTableCache_[sheetName];
}

/**
 * Membaca hanya `limit` baris terakhir sesuatu tab (contoh: 500 log audit terkini)
 * tanpa memuatkan keseluruhan jadual ke dalam memori.
 */
function readLastRows_(sheetName, limit) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sh) return [];
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const headers = SHEETS_SCHEMA[sheetName];
  const count = Math.min(limit, lastRow - 1);
  const startRow = lastRow - count + 1;
  const values = sh.getRange(startRow, 1, count, headers.length).getValues();
  perfMark_('readLastRows:' + sheetName);
  return values.map((row, idx) => {
    const obj = { _rowIndex: startRow + idx };
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

// Mengelakkan input pengguna yang bermula dengan '=' atau '+' ditafsir sebagai formula
function cellText_(v) {
  if (v === null || v === undefined) return '';
  const s = String(v);
  return /^[=+]/.test(s) ? "'" + s : s;
}

/**
 * Menulis banyak baris sekali gus sebagai teks biasa ('@').
 * Turut menambah baris kosong secara automatik jika pentadbir pernah memadam baris kosong di bawah helaian.
 */
function appendRowsAsText_(sheet, rowsArr) {
  if (!rowsArr || rowsArr.length === 0) return;
  const startRow = sheet.getLastRow() + 1;
  const neededLastRow = startRow + rowsArr.length - 1;
  if (neededLastRow > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), neededLastRow - sheet.getMaxRows());
  }
  const numCols = rowsArr[0].length;
  const range = sheet.getRange(startRow, 1, rowsArr.length, numCols);
  range.setNumberFormat('@');
  range.setValues(rowsArr.map(row => row.map(cellText_)));
  invalidateTableCache_(sheet.getName());
}

/**
 * Menulis satu baris baharu menggunakan fungsi penulisan pukal di atas.
 */
function appendRowAsText_(sheet, rowArr) {
  appendRowsAsText_(sheet, [rowArr]);
}

function updateRowCells_(sheetName, rowIndex, patchObj) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const headers = SHEETS_SCHEMA[sheetName];
  const cols = [];
  Object.keys(patchObj).forEach(key => {
    const colIdx = headers.indexOf(key) + 1;
    if (colIdx > 0) {
      cols.push({ col: colIdx, value: cellText_(patchObj[key]) });
    }
  });
  if (cols.length === 0) return;
  cols.sort((a, b) => a.col - b.col);

  // Kelompokkan lajur bersebelahan menjadi satu tulisan pukal (elak satu RPC bagi setiap sel)
  let i = 0;
  while (i < cols.length) {
    let j = i;
    while (j + 1 < cols.length && cols[j + 1].col === cols[j].col + 1) j++;
    const startCol = cols[i].col;
    const count = j - i + 1;
    const values = [];
    for (let k = i; k <= j; k++) values.push(cols[k].value);
    const range = sh.getRange(rowIndex, startCol, 1, count);
    range.setNumberFormat('@');
    range.setValues([values]);
    i = j + 1;
  }
  invalidateTableCache_(sheetName);
  perfMark_('updateRowCells:' + sheetName);
}

function writeAudit_(actorName, action, bookingId, detail) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('AuditLog');
  appendRowAsText_(sh, [
    'AUD-' + Date.now().toString(36).toUpperCase(),
    new Date().toISOString(),
    actorName || 'Sistem',
    action,
    bookingId || '-',
    detail || ''
  ]);
}

// ==========================================
// 6. SERVIS NOTIFIKASI E-MEL (MAILAPP)
// ==========================================

function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || '').trim());
}

function sendEmailSafe_(mailOptions, bookingId) {
  if (lockHeld_) {
    emailQueue_.push({ options: mailOptions, bookingId: bookingId });
    return true;
  }
  try {
    if (getMailQuota_() < 1) {
      auditFromEmail_('EMAIL_SKIPPED', bookingId || '-', 'Kuota harian MailApp telah habis.');
      return false;
    }
    MailApp.sendEmail(Object.assign({ name: 'Sistem e-Bilik' }, mailOptions));
    const recipientCount = String(mailOptions.to || '').split(',').filter(s => s.trim()).length || 1;
    mailQuotaRemaining_ = Math.max(0, mailQuotaRemaining_ - recipientCount);
    return true;
  } catch (err) {
    auditFromEmail_('EMAIL_ERROR', bookingId || '-', 'Gagal hantar e-mel: ' + (err && err.message ? err.message : String(err)));
    return false;
  }
}

function auditFromEmail_(action, bookingId, detail) {
  withWriteLock_(() => writeAudit_('Sistem E-mel', action, bookingId, detail));
}

function buildBookingDetailsTableHtml_(info) {
  const notesRow = info.notes
    ? '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;width:140px;">Catatan</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;">' + escapeHtmlServer_(info.notes) + '</td></tr>'
    : '';

  return (
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin:16px 0;background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;">' +
      '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;width:140px;">ID Tempahan</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;font-family:monospace;font-weight:bold;">' + escapeHtmlServer_(info.id) + '</td></tr>' +
      '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;">Mesyuarat</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;font-weight:bold;">' + escapeHtmlServer_(info.title) + '</td></tr>' +
      '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;">Bilik</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;">' + escapeHtmlServer_(info.roomName) + (info.roomLocation ? ' (' + escapeHtmlServer_(info.roomLocation) + ')' : '') + '</td></tr>' +
      '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;">Tarikh</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;font-weight:bold;">' + escapeHtmlServer_(info.date) + '</td></tr>' +
      '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;">Masa</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;">' + escapeHtmlServer_(info.startTime) + ' – ' + escapeHtmlServer_(info.endTime) + '</td></tr>' +
      '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;">Penganjur</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;">' + escapeHtmlServer_(info.organizer) + ' (' + escapeHtmlServer_(info.dept) + ')</td></tr>' +
      '<tr><td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#64748b;">Bil. Peserta</td>' +
      '<td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#0f172a;">' + escapeHtmlServer_(info.attendees) + ' orang</td></tr>' +
      notesRow +
    '</table>'
  );
}

/**
 * Senarai e-mel unik semua Admin & Super Admin aktif (kecuali akaun placeholder).
 * Menggunakan cache jadual Users permintaan semasa.
 */
function getAdminNotificationEmails_() {
  const adminEmails = [];
  readTable_('Users').forEach(u => {
    const role = String(u.role || '');
    const status = String(u.status || '');
    const email = String(u.email || '').trim().toLowerCase();
    if (status === 'active' && (role === 'admin' || role === 'super_admin') && isValidEmail_(email)) {
      if (adminEmails.indexOf(email) === -1 && email !== 'admin@ebilik.my') {
        adminEmails.push(email);
      }
    }
  });
  return adminEmails;
}

/**
 * Jadual butiran akaun (HTML) untuk e-mel berkaitan akaun pengguna.
 */
function buildAccountDetailsTableHtml_(info) {
  const rows = [
    ['Nama', info.name],
    ['E-mel', info.email],
    ['Jabatan', info.dept]
  ];
  if (info.statusLabel) rows.push(['Status', info.statusLabel]);
  return (
    '<table style="width:100%;border-collapse:collapse;font-size:13px;margin:16px 0;background:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;">' +
      rows.map((r, i) => {
        const border = i < rows.length - 1 ? 'border-bottom:1px solid #e2e8f0;' : '';
        return '<tr><td style="padding:8px 12px;' + border + 'color:#64748b;width:140px;">' + escapeHtmlServer_(r[0]) + '</td>' +
          '<td style="padding:8px 12px;' + border + 'color:#0f172a;font-weight:bold;">' + escapeHtmlServer_(r[1]) + '</td></tr>';
      }).join('') +
    '</table>'
  );
}

/**
 * 1. Maklumkan kepada semua Admin & Super Admin aktif apabila pengguna biasa membuat tempahan baharu.
 */
function notifyAdminsNewUserBooking_(actor, room, bookingInfo) {
  const adminEmails = getAdminNotificationEmails_();
  if (adminEmails.length === 0) return;

  const details = Object.assign({}, bookingInfo, {
    roomName: room ? room.name : bookingInfo.roomId,
    roomLocation: room ? room.location : ''
  });

  const subject = '[e-Bilik] Permohonan Tempahan Baharu: ' + details.title + ' (' + details.date + ')';
  const plainBody =
    'Assalamualaikum & Salam Sejahtera Pentadbir,\n\n' +
    'Satu permohonan tempahan bilik baharu telah dihantar oleh pengguna dan sedang menunggu kelulusan anda:\n\n' +
    'ID Tempahan: ' + details.id + '\n' +
    'Pemohon: ' + actor.name + ' (' + actor.email + ')\n' +
    'Tajuk Mesyuarat: ' + details.title + '\n' +
    'Bilik: ' + details.roomName + '\n' +
    'Tarikh: ' + details.date + '\n' +
    'Masa: ' + details.startTime + ' - ' + details.endTime + '\n' +
    'Penganjur / Jabatan: ' + details.organizer + ' (' + details.dept + ')\n' +
    'Peserta: ' + details.attendees + ' orang\n' +
    (details.notes ? 'Catatan: ' + details.notes + '\n' : '') +
    '\nSila log masuk ke Dashboard Pentadbir e-Bilik untuk meluluskan atau membatalkan permohonan ini.\n';

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#d97706;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Tindakan Pentadbir Diperlukan</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">Permohonan Tempahan Bilik Baharu</h2>' +
      '</div>' +
      '<div style="padding:20px;">' +
        '<p style="margin:0 0 12px;font-size:14px;">Assalamualaikum &amp; Salam Sejahtera,</p>' +
        '<p style="margin:0 0 12px;font-size:13px;line-height:1.5;">Pengguna <strong>' + escapeHtmlServer_(actor.name) + '</strong> (' + escapeHtmlServer_(actor.email) + ') telah menghantar permohonan tempahan bilik mesyuarat yang memerlukan kelulusan:</p>' +
        buildBookingDetailsTableHtml_(details) +
        '<p style="margin:16px 0 0;font-size:12px;color:#64748b;">Sila buka <strong>Dashboard Pentadbir e-Bilik</strong> untuk menyemak dan meluluskan tempahan ini.</p>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: adminEmails.join(','),
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, details.id);
}

/**
 * 2. Hantar e-mel pengesahan kepada pemohon apabila tempahan disahkan (confirmed).
 */
function notifyApplicantBookingConfirmed_(applicant, room, bookingInfo) {
  if (!applicant || !isValidEmail_(applicant.email)) return;
  const recipientEmail = String(applicant.email).trim().toLowerCase();
  if (recipientEmail === 'admin@ebilik.my') return;

  const details = Object.assign({}, bookingInfo, {
    roomName: room ? room.name : bookingInfo.roomId,
    roomLocation: room ? room.location : ''
  });

  const subject = '[e-Bilik] Tempahan Disahkan: ' + details.title + ' (' + details.date + ')';
  const plainBody =
    'Assalamualaikum & Salam Sejahtera ' + applicant.name + ',\n\n' +
    'Sukacita dimaklumkan bahawa tempahan bilik mesyuarat anda telah DISAHKAN.\n\n' +
    'ID Tempahan: ' + details.id + '\n' +
    'Tajuk Mesyuarat: ' + details.title + '\n' +
    'Bilik: ' + details.roomName + '\n' +
    'Tarikh: ' + details.date + '\n' +
    'Masa: ' + details.startTime + ' - ' + details.endTime + '\n' +
    'Penganjur / Jabatan: ' + details.organizer + ' (' + details.dept + ')\n' +
    'Peserta: ' + details.attendees + ' orang\n' +
    (details.notes ? 'Catatan: ' + details.notes + '\n' : '') +
    '\nTerima kasih kerana menggunakan ' + SYSTEM_NAME + '.\n';

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#059669;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Status: Disahkan</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">Tempahan Bilik Mesyuarat Disahkan</h2>' +
      '</div>' +
      '<div style="padding:20px;">' +
        '<p style="margin:0 0 12px;font-size:14px;">Assalamualaikum &amp; Salam Sejahtera <strong>' + escapeHtmlServer_(applicant.name) + '</strong>,</p>' +
        '<p style="margin:0 0 12px;font-size:13px;line-height:1.5;">Tempahan bilik mesyuarat anda telah diluluskan dan disahkan seperti butiran berikut:</p>' +
        buildBookingDetailsTableHtml_(details) +
        '<p style="margin:16px 0 0;font-size:12px;color:#64748b;">Sekiranya terdapat perubahan atau pembatalan, sila kemas kini melalui sistem e-Bilik supaya slot dapat dibuka kepada pengguna lain.</p>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: recipientEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, details.id);
}

/**
 * 2b. Hantar e-mel makluman kepada pemohon apabila tempahan ditolak atau dibatalkan oleh pentadbir.
 * prevStatus menentukan ayat: 'confirmed' -> Dibatalkan, selainnya -> Ditolak.
 */
function notifyApplicantBookingRejected_(applicant, room, bookingInfo, prevStatus) {
  if (!applicant || !isValidEmail_(applicant.email)) return;
  const recipientEmail = String(applicant.email).trim().toLowerCase();
  if (recipientEmail === 'admin@ebilik.my') return;

  const wasConfirmed = String(prevStatus || '') === 'confirmed';
  const statusLabel = wasConfirmed ? 'Dibatalkan' : 'Ditolak';
  const leadPlain = wasConfirmed
    ? 'Dukacita dimaklumkan bahawa tempahan bilik mesyuarat anda yang telah disahkan sebelum ini telah DIBATALKAN oleh pentadbir.'
    : 'Dukacita dimaklumkan bahawa permohonan tempahan bilik mesyuarat anda telah DITOLAK oleh pentadbir.';
  const leadHtml = wasConfirmed
    ? 'Dukacita dimaklumkan bahawa tempahan bilik mesyuarat anda yang telah disahkan sebelum ini telah <strong>DIBATALKAN</strong> oleh pentadbir.'
    : 'Dukacita dimaklumkan bahawa permohonan tempahan bilik mesyuarat anda telah <strong>DITOLAK</strong> oleh pentadbir.';

  const details = Object.assign({}, bookingInfo, {
    roomName: room ? room.name : bookingInfo.roomId,
    roomLocation: room ? room.location : ''
  });

  const subject = '[e-Bilik] Tempahan ' + statusLabel + ': ' + details.title + ' (' + details.date + ')';
  const plainBody =
    'Assalamualaikum & Salam Sejahtera ' + applicant.name + ',\n\n' +
    leadPlain + '\n\n' +
    'ID Tempahan: ' + details.id + '\n' +
    'Tajuk Mesyuarat: ' + details.title + '\n' +
    'Bilik: ' + details.roomName + '\n' +
    'Tarikh: ' + details.date + '\n' +
    'Masa: ' + details.startTime + ' - ' + details.endTime + '\n' +
    'Penganjur / Jabatan: ' + details.organizer + ' (' + details.dept + ')\n' +
    'Peserta: ' + details.attendees + ' orang\n' +
    'Status: ' + statusLabel + '\n' +
    (details.notes ? 'Catatan: ' + details.notes + '\n' : '') +
    '\nJika anda mempunyai pertanyaan, sila hubungi pentadbir. Anda boleh membuat permohonan baharu untuk slot lain melalui ' + SYSTEM_NAME + '.\n';

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#be123c;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Status: ' + statusLabel + '</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">Tempahan Bilik Mesyuarat ' + statusLabel + '</h2>' +
      '</div>' +
      '<div style="padding:20px;">' +
        '<p style="margin:0 0 12px;font-size:14px;">Assalamualaikum &amp; Salam Sejahtera <strong>' + escapeHtmlServer_(applicant.name) + '</strong>,</p>' +
        '<p style="margin:0 0 12px;font-size:13px;line-height:1.5;">' + leadHtml + '</p>' +
        buildBookingDetailsTableHtml_(details) +
        '<p style="margin:16px 0 0;font-size:12px;color:#64748b;">Jika anda mempunyai pertanyaan, sila hubungi pentadbir. Anda boleh membuat permohonan baharu untuk slot lain melalui ' + escapeHtmlServer_(SYSTEM_NAME) + '.</p>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: recipientEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, details.id);
}

/**
 * 3. Hantar satu e-mel ringkasan kepada pemohon bagi keseluruhan Siri Tempahan Berulang.
 */
function notifyApplicantSeriesConfirmed_(applicant, room, seriesId, rows) {
  if (!applicant || !isValidEmail_(applicant.email) || !rows.length) return;
  const recipientEmail = String(applicant.email).trim().toLowerCase();
  if (recipientEmail === 'admin@ebilik.my') return;

  const first = rows[0];
  const datesList = rows.map(r => normDate_(r.date));
  const roomName = room ? room.name : first.room_id;

  const subject = '[e-Bilik] Siri Tempahan Berulang Disahkan: ' + first.title + ' (' + rows.length + ' Sesi)';
  const plainBody =
    'Assalamualaikum & Salam Sejahtera ' + applicant.name + ',\n\n' +
    'Siri tempahan bilik mesyuarat berulang anda sebanyak ' + rows.length + ' sesi telah DISAHKAN.\n\n' +
    'ID Siri: ' + seriesId + '\n' +
    'Tajuk Mesyuarat: ' + first.title + '\n' +
    'Bilik: ' + roomName + '\n' +
    'Masa: ' + normTime_(first.start_time) + ' - ' + normTime_(first.end_time) + '\n' +
    'Tarikh Sesi:\n- ' + datesList.join('\n- ') + '\n\n' +
    'Terima kasih kerana menggunakan ' + SYSTEM_NAME + '.\n';

  const dateChipsHtml = datesList.map(d =>
    '<span style="display:inline-block;margin:2px 4px 2px 0;padding:3px 8px;background:#ecfdf5;border:1px solid #a7f3d0;color:#065f46;border-radius:6px;font-size:12px;font-family:monospace;">' +
    escapeHtmlServer_(d) + '</span>'
  ).join('');

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#4f46e5;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Siri Tempahan Berulang Disahkan</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">' + escapeHtmlServer_(first.title) + ' (' + rows.length + ' Sesi)</h2>' +
      '</div>' +
      '<div style="padding:20px;font-size:13px;">' +
        '<p style="margin:0 0 12px;">Assalamualaikum &amp; Salam Sejahtera <strong>' + escapeHtmlServer_(applicant.name) + '</strong>,</p>' +
        '<p style="margin:0 0 8px;"><strong>Bilik:</strong> ' + escapeHtmlServer_(roomName) + '</p>' +
        '<p style="margin:0 0 8px;"><strong>Masa:</strong> ' + escapeHtmlServer_(normTime_(first.start_time)) + ' – ' + escapeHtmlServer_(normTime_(first.end_time)) + '</p>' +
        '<p style="margin:0 0 8px;"><strong>ID Siri:</strong> <span style="font-family:monospace;">' + escapeHtmlServer_(seriesId) + '</span></p>' +
        '<div style="margin-top:12px;"><strong>Senarai Tarikh Disahkan:</strong><div style="margin-top:6px;">' + dateChipsHtml + '</div></div>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: recipientEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, seriesId);
}

/**
 * 3b. Hantar satu e-mel ringkasan kepada pemohon apabila siri tempahan dibatalkan oleh pentadbir.
 */
function notifyApplicantSeriesCancelled_(applicant, room, seriesId, rows) {
  if (!applicant || !isValidEmail_(applicant.email) || !rows.length) return;
  const recipientEmail = String(applicant.email).trim().toLowerCase();
  if (recipientEmail === 'admin@ebilik.my') return;

  const first = rows[0];
  const datesList = rows.map(r => normDate_(r.date)).sort();
  const roomName = room ? room.name : first.room_id;
  const title = String(first.title || '');

  const subject = '[e-Bilik] Siri Tempahan Dibatalkan: ' + title + ' (' + rows.length + ' Sesi)';
  const plainBody =
    'Assalamualaikum & Salam Sejahtera ' + applicant.name + ',\n\n' +
    'Dukacita dimaklumkan bahawa ' + rows.length + ' sesi dalam siri tempahan bilik mesyuarat anda telah DIBATALKAN oleh pentadbir.\n\n' +
    'ID Siri: ' + seriesId + '\n' +
    'Tajuk Mesyuarat: ' + title + '\n' +
    'Bilik: ' + roomName + '\n' +
    'Masa: ' + normTime_(first.start_time) + ' - ' + normTime_(first.end_time) + '\n' +
    'Tarikh Sesi Dibatalkan:\n- ' + datesList.join('\n- ') + '\n\n' +
    'Jika anda mempunyai pertanyaan, sila hubungi pentadbir. Anda boleh membuat permohonan baharu untuk slot lain melalui ' + SYSTEM_NAME + '.\n';

  const dateChipsHtml = datesList.map(d =>
    '<span style="display:inline-block;margin:2px 4px 2px 0;padding:3px 8px;background:#fff1f2;border:1px solid #fecdd3;color:#9f1239;border-radius:6px;font-size:12px;font-family:monospace;">' +
    escapeHtmlServer_(d) + '</span>'
  ).join('');

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#be123c;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Siri Tempahan Dibatalkan</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">' + escapeHtmlServer_(title) + ' (' + rows.length + ' Sesi)</h2>' +
      '</div>' +
      '<div style="padding:20px;font-size:13px;">' +
        '<p style="margin:0 0 12px;">Assalamualaikum &amp; Salam Sejahtera <strong>' + escapeHtmlServer_(applicant.name) + '</strong>,</p>' +
        '<p style="margin:0 0 12px;">Dukacita dimaklumkan bahawa <strong>' + rows.length + ' sesi</strong> dalam siri tempahan bilik mesyuarat anda telah <strong>DIBATALKAN</strong> oleh pentadbir.</p>' +
        '<p style="margin:0 0 8px;"><strong>Bilik:</strong> ' + escapeHtmlServer_(roomName) + '</p>' +
        '<p style="margin:0 0 8px;"><strong>Masa:</strong> ' + escapeHtmlServer_(normTime_(first.start_time)) + ' – ' + escapeHtmlServer_(normTime_(first.end_time)) + '</p>' +
        '<p style="margin:0 0 8px;"><strong>ID Siri:</strong> <span style="font-family:monospace;">' + escapeHtmlServer_(seriesId) + '</span></p>' +
        '<div style="margin-top:12px;"><strong>Senarai Tarikh Dibatalkan:</strong><div style="margin-top:6px;">' + dateChipsHtml + '</div></div>' +
        '<p style="margin:16px 0 0;font-size:12px;color:#64748b;">Jika anda mempunyai pertanyaan, sila hubungi pentadbir. Anda boleh membuat permohonan baharu untuk slot lain melalui ' + escapeHtmlServer_(SYSTEM_NAME) + '.</p>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: recipientEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, seriesId);
}

/**
 * 4. Maklumkan kepada pengguna baharu apabila akaun dicipta & diaktifkan oleh pentadbir.
 * Kata laluan sementara yang dijana automatik disertakan dalam e-mel dan wajib ditukar
 * semasa log masuk pertama.
 */
function notifyNewUserAccountCreated_(info) {
  if (!info || !isValidEmail_(info.email)) return;
  const recipientEmail = String(info.email).trim().toLowerCase();
  if (recipientEmail === 'admin@ebilik.my') return;

  const name = String(info.name || '');
  const email = recipientEmail;
  const dept = String(info.dept || '');
  const tempPassword = String(info.tempPassword || '');

  const subject = '[e-Bilik] Akaun Anda Telah Dicipta — Kata Laluan Sementara';
  const plainBody =
    'Assalamualaikum & Salam Sejahtera ' + name + ',\n\n' +
    'Sukacita dimaklumkan bahawa akaun ' + SYSTEM_NAME + ' anda telah dicipta dan diaktifkan oleh pentadbir.\n\n' +
    'Nama: ' + name + '\n' +
    'E-mel: ' + email + '\n' +
    'Jabatan: ' + dept + '\n' +
    'Status: Aktif\n' +
    'Kata laluan sementara: ' + tempPassword + '\n\n' +
    'PENTING: Anda WAJIB menukar kata laluan sementara ini semasa log masuk pertama. Aplikasi hanya boleh digunakan selepas kata laluan baharu ditetapkan.\n' +
    'Jika anda tidak mengetahui kata laluan atau tidak meminta akaun ini, hubungi pentadbir.\n';

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#4f46e5;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Status: Aktif</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">Akaun e-Bilik Dicipta</h2>' +
      '</div>' +
      '<div style="padding:20px;">' +
        '<p style="margin:0 0 12px;font-size:14px;">Assalamualaikum &amp; Salam Sejahtera <strong>' + escapeHtmlServer_(name) + '</strong>,</p>' +
        '<p style="margin:0 0 12px;font-size:13px;line-height:1.5;">Akaun anda telah dicipta dan diaktifkan oleh pentadbir.</p>' +
        buildAccountDetailsTableHtml_({ name: name, email: email, dept: dept, statusLabel: 'Aktif' }) +
        '<div style="margin:0 0 16px;padding:14px 16px;background:#eef2ff;border:1px solid #c7d2fe;border-radius:8px;">' +
          '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;color:#4338ca;font-weight:bold;">Kata Laluan Sementara</div>' +
          '<div style="margin-top:6px;font-family:monospace;font-size:20px;font-weight:bold;color:#1e1b4b;letter-spacing:1px;">' + escapeHtmlServer_(tempPassword) + '</div>' +
        '</div>' +
        '<p style="margin:0 0 8px;font-size:13px;line-height:1.5;">Sila log masuk menggunakan alamat e-mel ini bersama kata laluan sementara di atas. Anda <strong>WAJIB</strong> menukar kata laluan tersebut semasa log masuk pertama sebelum boleh menggunakan aplikasi.</p>' +
        '<p style="margin:0;font-size:12px;color:#64748b;">Jika anda tidak mengetahui kata laluan atau tidak meminta akaun ini, hubungi pentadbir.</p>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: recipientEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, '-');
}

/**
 * 5. Maklumkan kepada semua Admin & Super Admin aktif apabila terdapat pendaftaran kendiri
 * akaun baharu yang menunggu kelulusan.
 */
function notifyAdminsPendingSignup_(newUser, adminEmails) {
  if (!newUser) return;
  const recipients = adminEmails || getAdminNotificationEmails_();
  if (!recipients || recipients.length === 0) return;

  const name = String(newUser.name || '');
  const email = String(newUser.email || '').trim().toLowerCase();
  const dept = String(newUser.dept || '');

  const subject = '[e-Bilik] Pendaftaran Akaun Baharu Menunggu Kelulusan: ' + name;
  const plainBody =
    'Assalamualaikum & Salam Sejahtera Pentadbir,\n\n' +
    'Satu pendaftaran akaun pengguna baharu telah dibuat dan sedang menunggu kelulusan anda:\n\n' +
    'Nama: ' + name + '\n' +
    'E-mel: ' + email + '\n' +
    'Jabatan: ' + dept + '\n' +
    'Status: Menunggu Kelulusan\n\n' +
    'Sila log masuk ke Dashboard Pentadbir e-Bilik untuk meluluskan atau menolak akaun ini.\n';

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#d97706;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Tindakan Pentadbir Diperlukan</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">Pendaftaran Akaun Baharu</h2>' +
      '</div>' +
      '<div style="padding:20px;">' +
        '<p style="margin:0 0 12px;font-size:14px;">Assalamualaikum &amp; Salam Sejahtera Pentadbir,</p>' +
        '<p style="margin:0 0 12px;font-size:13px;line-height:1.5;">Seorang pengguna telah mendaftar akaun baharu dan memerlukan kelulusan anda:</p>' +
        buildAccountDetailsTableHtml_({ name: name, email: email, dept: dept, statusLabel: 'Menunggu Kelulusan' }) +
        '<p style="margin:16px 0 0;font-size:12px;color:#64748b;">Sila buka <strong>Dashboard Pentadbir e-Bilik</strong> untuk meluluskan atau menolak akaun ini.</p>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: recipients.join(','),
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, '-');
}

/**
 * 6. Maklumkan kepada pengguna apabila akaun pending mereka diluluskan & diaktifkan oleh pentadbir.
 */
function notifyApplicantAccountApproved_(info) {
  if (!info || !isValidEmail_(info.email)) return;
  const recipientEmail = String(info.email).trim().toLowerCase();
  if (recipientEmail === 'admin@ebilik.my') return;

  const name = String(info.name || '');
  const email = recipientEmail;
  const dept = String(info.dept || '');

  const subject = '[e-Bilik] Akaun Anda Telah Diluluskan & Diaktifkan';
  const plainBody =
    'Assalamualaikum & Salam Sejahtera ' + name + ',\n\n' +
    'Sukacita dimaklumkan bahawa akaun ' + SYSTEM_NAME + ' anda telah DILULUSKAN dan diaktifkan.\n\n' +
    'Nama: ' + name + '\n' +
    'E-mel: ' + email + '\n' +
    'Jabatan: ' + dept + '\n' +
    'Status: Aktif\n\n' +
    'Anda kini boleh log masuk menggunakan alamat e-mel ini bersama kata laluan yang anda tetapkan semasa pendaftaran.\n' +
    'Jika anda terlupa kata laluan, gunakan fungsi "Lupa Kata Laluan" pada halaman log masuk untuk menetapkan kata laluan baharu.\n';

  const htmlBody =
    '<div style="font-family:Inter,Arial,sans-serif;max-width:560px;margin:0 auto;color:#1e293b;border:1px solid #e2e8f0;border-radius:12px;overflow:hidden;">' +
      '<div style="background:#059669;color:#ffffff;padding:16px 20px;">' +
        '<div style="font-size:11px;text-transform:uppercase;letter-spacing:0.5px;opacity:0.9;">Status: Aktif</div>' +
        '<h2 style="margin:4px 0 0;font-size:17px;">Akaun e-Bilik Diluluskan</h2>' +
      '</div>' +
      '<div style="padding:20px;">' +
        '<p style="margin:0 0 12px;font-size:14px;">Assalamualaikum &amp; Salam Sejahtera <strong>' + escapeHtmlServer_(name) + '</strong>,</p>' +
        '<p style="margin:0 0 12px;font-size:13px;line-height:1.5;">Sukacita dimaklumkan bahawa akaun anda telah <strong>DILULUSKAN</strong> dan diaktifkan oleh pentadbir.</p>' +
        buildAccountDetailsTableHtml_({ name: name, email: email, dept: dept, statusLabel: 'Aktif' }) +
        '<p style="margin:16px 0 8px;font-size:13px;line-height:1.5;">Anda kini boleh log masuk menggunakan alamat e-mel ini bersama kata laluan yang anda tetapkan semasa pendaftaran.</p>' +
        '<p style="margin:0;font-size:12px;color:#64748b;">Jika anda terlupa kata laluan, gunakan fungsi <strong>Lupa Kata Laluan</strong> pada halaman log masuk untuk menetapkan kata laluan baharu.</p>' +
      '</div>' +
    '</div>';

  sendEmailSafe_({
    to: recipientEmail,
    subject: subject,
    body: plainBody,
    htmlBody: htmlBody
  }, '-');
}

// ==========================================
// 7. PENGESAHAN SESI & AKAUN PENGGUNA
// ==========================================

// Lajur `token` menyimpan senarai JSON sesi aktif: [{ h: hash_token, e: masa_tamat_ms }]
function readSessions_(user) {
  try {
    const list = JSON.parse(user.token || '[]');
    return Array.isArray(list) ? list.filter(x => x && Number(x.e) > Date.now()) : [];
  } catch (e) {
    return [];
  }
}

function addSession_(user, keep, extraPatch) {
  const token = Utilities.getUuid();
  const list = keep.concat([{ h: sha256Hex_(token), e: Date.now() + TOKEN_TTL_MS }]).slice(-MAX_SESSIONS);
  const patch = Object.assign({}, extraPatch || {}, { token: JSON.stringify(list), token_expiry: '' });
  updateRowCells_('Users', user._rowIndex, patch);
  return token;
}

function getUserByToken_(token, opts) {
  if (!token) return null;
  const h = sha256Hex_(token);
  const users = readTable_('Users', opts);
  for (let i = 0; i < users.length; i++) {
    if (readSessions_(users[i]).some(x => x.h === h)) return users[i];
  }
  return null;
}

function findUserByEmail_(email, opts) {
  return readTable_('Users', opts).find(u => String(u.email).trim().toLowerCase() === email) || null;
}

function isAdminUser_(u) {
  return !!(u && u.status === 'active' && (u.role === 'admin' || u.role === 'super_admin'));
}

function sanitizeProfile_(u) {
  if (!u) return null;
  return {
    id: String(u.id),
    name: String(u.name),
    email: String(u.email),
    dept: String(u.dept),
    role: String(u.role),
    status: String(u.status),
    must_change_password: String(u.must_change_password) === '1'
  };
}

function handleLogin_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  const password = String(body.password || '');
  if (!email || !password) return { ok: false, error: 'Sila masukkan e-mel dan kata laluan.' };

  const failKey = 'login_fail_' + sha256Hex_(email);
  const failRaw = rateRead_(failKey);
  if (rateCount_(failKey, failRaw) >= 10) {
    return { ok: false, error: 'Terlalu banyak cubaan. Sila cuba lagi dalam 15 minit.' };
  }

  const found = findUserByEmail_(email);
  if (!found || !verifyPassword_(password, found.password_hash)) {
    rateHit_(failKey, 900, failRaw);
    return { ok: false, error: 'E-mel atau kata laluan tidak sah.' };
  }
  perfMark_('loginVerify');

  // Hash naik taraf (legacy -> v2) dikira DI LUAR kunci supaya kunci tidak lama dipegang
  const needsUpgrade = String(found.password_hash).indexOf('v2$') !== 0;
  const upgradedHash = needsUpgrade ? hashPassword_(password) : '';
  perfMark_('loginUpgradeHash');

  // Simpan token sesi baharu di bawah kunci supaya log masuk serentak tidak menimpa sesi lain
  return withWriteLock_(() => {
    const user = findUserByEmail_(email, { fresh: true });
    if (!user || user.password_hash !== found.password_hash) {
      return { ok: false, error: 'Sila cuba log masuk semula.' };
    }
    CacheService.getScriptCache().remove(failKey);
    const extraPatch = needsUpgrade ? { password_hash: upgradedHash } : null;
    return { ok: true, token: addSession_(user, readSessions_(user), extraPatch), profile: sanitizeProfile_(user) };
  });
}

function handleSignup_(body) {
  const name = String(body.name || '').trim();
  const dept = String(body.dept || '').trim();
  const email = String(body.email || '').trim().toLowerCase();
  const password = String(body.password || '');

  if (!name || !dept || !email || password.length < 8) {
    return { ok: false, error: 'Sila lengkapkan semua maklumat (kata laluan min. 8 aksara).' };
  }
  if (!isValidEmail_(email) || email.length > 150 || name.length > 100 || dept.length > 100 || password.length > 100) {
    return { ok: false, error: 'E-mel tidak sah atau maklumat terlalu panjang.' };
  }
  const rateRaw = rateRead_('signup_all');
  if (rateCount_('signup_all', rateRaw) >= 30) {
    return { ok: false, error: 'Terlalu banyak pendaftaran. Sila cuba sebentar lagi.' };
  }
  if (findUserByEmail_(email)) {
    return { ok: false, error: 'E-mel ini telah didaftarkan.' };
  }
  rateHit_('signup_all', 3600, rateRaw);

  // Hash kata laluan (v2, 1000 iterasi) dikira sebelum kunci diperoleh
  const passwordHash = hashPassword_(password);
  perfMark_('signupHash');

  return withWriteLock_(() => {
    if (findUserByEmail_(email, { fresh: true })) {
      return { ok: false, error: 'E-mel ini telah didaftarkan.' };
    }
    // Ambil senarai admin daripada cache Users segar tadi (sebelum baris baharu ditambah)
    const adminEmails = getAdminNotificationEmails_();
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
    const newId = Utilities.getUuid();
    const newRowIndex = sh.getLastRow() + 1;
    appendRowAsText_(sh, [
      newId, name, email, passwordHash, dept, 'user', 'pending', '', '', new Date().toISOString(), ''
    ]);
    const token = addSession_({ _rowIndex: newRowIndex }, [], null);

    writeAudit_(name + ' (' + email + ')', 'ADD_USER', '-', 'Pendaftaran kendiri akaun baharu (status: pending)');

    // Maklumkan kepada admin (dihantar selepas kunci dilepaskan)
    notifyAdminsPendingSignup_({ name: name, email: email, dept: dept }, adminEmails);

    return {
      ok: true,
      token: token,
      profile: { id: newId, name: name, email: email, dept: dept, role: 'user', status: 'pending', must_change_password: false }
    };
  });
}

function handleLogout_(token) {
  // Dipanggil di dalam withWriteLock_; baca segar supaya sesi terkini tidak ditimpa
  const user = getUserByToken_(token, { fresh: true });
  if (user) {
    const h = sha256Hex_(token);
    updateRowCells_('Users', user._rowIndex, {
      token: JSON.stringify(readSessions_(user).filter(x => x.h !== h))
    });
  }
  return { ok: true };
}

function handleChangePassword_(token, body) {
  const actor = getUserByToken_(token);
  if (!actor) return { ok: false, error: 'Sesi tamat. Sila log masuk semula.' };

  const failKey = 'pwchange_fail_' + actor.id;
  const failRaw = rateRead_(failKey);
  if (rateCount_(failKey, failRaw) >= 5) {
    return { ok: false, error: 'Terlalu banyak cubaan. Sila cuba lagi dalam 15 minit.' };
  }
  const currentPass = String(body.currentPassword || '');
  if (!verifyPassword_(currentPass, actor.password_hash)) {
    rateHit_(failKey, 900, failRaw);
    return { ok: false, error: 'Kata laluan semasa tidak betul.' };
  }

  const newPass = String(body.newPassword || '');
  if (newPass.length < 8 || newPass.length > 100) {
    return { ok: false, error: 'Kata laluan baharu mestilah 8 hingga 100 aksara.' };
  }
  if (newPass === currentPass) {
    return { ok: false, error: 'Kata laluan baharu mestilah berbeza daripada kata laluan semasa.' };
  }

  // Pengesahan & hash kata laluan baharu berlaku DI LUAR kunci
  const passwordHash = hashPassword_(newPass);
  perfMark_('changePasswordHash');

  return withWriteLock_(() => {
    const fresh = getUserByToken_(token, { fresh: true });
    if (!fresh || fresh.id !== actor.id) {
      return { ok: false, error: 'Sesi tamat. Sila log masuk semula.' };
    }
    if (fresh.password_hash !== actor.password_hash) {
      return { ok: false, error: 'Kata laluan telah berubah. Sila log masuk semula.' };
    }
    const h = sha256Hex_(token);
    updateRowCells_('Users', fresh._rowIndex, {
      password_hash: passwordHash,
      token: JSON.stringify(readSessions_(fresh).filter(x => x.h === h)), // Kekalkan peranti semasa sahaja
      must_change_password: ''
    });
    CacheService.getScriptCache().remove(failKey);
    writeAudit_(actor.name, 'UPDATE_USER', '-', 'Kata laluan ditukar');
    return { ok: true };
  });
}

function handleForgotPassword_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  if (!email) return { ok: false, error: 'Masukkan alamat e-mel anda.' };

  const id = sha256Hex_(email);
  const reqRaw = rateRead_('reset_req_' + id);
  if (rateCount_('reset_req_' + id, reqRaw) >= 1) return { ok: true };
  rateHit_('reset_req_' + id, 900, reqRaw);

  const user = findUserByEmail_(email);
  if (!user) return { ok: true };

  const code = Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
  const cache = CacheService.getScriptCache();
  cache.put('reset_code_' + id, sha256Hex_(code), 900);
  cache.remove('reset_fail_' + id);

  sendEmailSafe_({
    to: user.email,
    subject: 'Kod Tetapan Semula Kata Laluan e-Bilik',
    body: 'Assalamualaikum & Salam Sejahtera ' + user.name + ',\n\n' +
          'Kod tetapan semula kata laluan anda ialah:\n\n' + code + '\n\n' +
          'Kod ini sah selama 15 minit. Jika anda tidak memintanya, abaikan e-mel ini; kata laluan anda tidak berubah.\n'
  }, '-');
  return { ok: true };
}

function handleResetPassword_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  const code = String(body.code || '').trim().toUpperCase();
  const newPass = String(body.newPassword || '');
  if (newPass.length < 8 || newPass.length > 100) {
    return { ok: false, error: 'Kata laluan baharu mestilah 8 hingga 100 aksara.' };
  }

  const id = sha256Hex_(email);
  const cache = CacheService.getScriptCache();
  const stored = cache.get('reset_code_' + id);
  const invalid = { ok: false, error: 'Kod tidak sah atau telah tamat tempoh.' };
  const failKey = 'reset_fail_' + id;
  const failRaw = rateRead_(failKey);

  if (!stored || rateCount_(failKey, failRaw) >= 5) return invalid;
  if (sha256Hex_(code) !== stored) {
    rateHit_(failKey, 900, failRaw);
    return invalid;
  }

  const user = findUserByEmail_(email);
  if (!user) return invalid;

  // Hash kata laluan baharu dikira DI LUAR kunci
  const passwordHash = hashPassword_(newPass);
  perfMark_('resetPasswordHash');

  return withWriteLock_(() => {
    // Semak semula kod di dalam kunci supaya kod tidak boleh digunakan dua kali
    const storedNow = cache.get('reset_code_' + id);
    if (!storedNow || storedNow !== stored) return invalid;
    const freshUser = findUserByEmail_(email, { fresh: true });
    if (!freshUser) return invalid;

    cache.remove('reset_code_' + id);
    cache.remove('login_fail_' + id);
    updateRowCells_('Users', freshUser._rowIndex, {
      password_hash: passwordHash,
      token: '',
      token_expiry: '',
      must_change_password: ''
    });
    writeAudit_(freshUser.email, 'UPDATE_USER', '-', 'Kata laluan ditetapkan semula dengan kod e-mel');
    return { ok: true };
  });
}

// ==========================================
// 8. PEMUATAN DATA AWAL (AWAM, USER & ADMIN)
// ==========================================

function handleGetInitData_(actor) {
  const active = !!(actor && actor.status === 'active');
  // Akaun yang masih perlu menukar kata laluan sementara tidak diberi data pentadbir
  const admin = isAdminUser_(actor) && String(actor.must_change_password) !== '1';
  const bounds = publicBounds_();

  const rooms = readTable_('Rooms')
    .map(r => {
      let fac = [];
      try { fac = JSON.parse(r.facilities || '[]'); } catch (e) { fac = []; }
      return {
        id: String(r.id),
        name: String(r.name),
        location: String(r.location),
        capacity: Number(r.capacity) || 10,
        status: String(r.status) || 'active',
        facilities: Array.isArray(fac) ? fac : []
      };
    })
    .sort((a, b) => a.name.localeCompare(b.name));

  // Pelawat awam atau akaun belum aktif: tapis baris mentah dahulu sebelum normalisasi
  const rawBookings = readTable_('Bookings');
  const visibleRaw = active
    ? rawBookings
    : rawBookings.filter(b => {
        if (String(b.status || 'pending') !== 'confirmed') return false;
        const d = normDate_(b.date);
        return d >= bounds.start && d <= bounds.end;
      });

  const visibleBookings = visibleRaw.map(b => ({
    id: String(b.id),
    room_id: String(b.room_id),
    date: normDate_(b.date),
    start_time: normTime_(b.start_time),
    end_time: normTime_(b.end_time),
    title: String(b.title || ''),
    organizer: String(b.organizer || ''),
    dept: String(b.dept || ''),
    attendees: Number(b.attendees) || 1,
    notes: active ? String(b.notes || '') : '',
    status: String(b.status || 'pending'),
    mine: active ? String(b.created_by) === String(actor.id) : false,
    series_id: b.series_id ? String(b.series_id) : null
  }));

  let profiles = [];
  let auditLogs = [];

  if (admin) {
    profiles = readTable_('Users')
      .map(sanitizeProfile_)
      .sort((a, b) => a.name.localeCompare(b.name));

    auditLogs = readLastRows_('AuditLog', AUDIT_INIT_LIMIT)
      .map(l => ({
        id: String(l.id),
        timestamp: String(l.timestamp),
        actor: String(l.actor),
        action: String(l.action),
        booking_id: String(l.booking_id),
        detail: String(l.detail)
      }))
      .reverse();
  }

  return {
    ok: true,
    profile: sanitizeProfile_(actor),
    rooms: rooms,
    bookings: visibleBookings,
    profiles: profiles,
    auditLogs: auditLogs
  };
}

// ==========================================
// 9. PENGESAHAN PERATURAN & PENGURUSAN TEMPAHAN
// ==========================================

function hasTimeConflict_(existingBookings, roomId, dateStr, startTime, endTime) {
  const newStart = timeToMin_(startTime);
  const newEnd = timeToMin_(endTime);
  return existingBookings.some(b => {
    if (String(b.status) === 'rejected') return false;
    if (String(b.room_id) !== String(roomId)) return false;
    if (normDate_(b.date) !== dateStr) return false;
    const existStart = timeToMin_(b.start_time);
    const existEnd = timeToMin_(b.end_time);
    return newStart < existEnd && newEnd > existStart;
  });
}

function isRealDate_(s) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(s)) return false;
  const d = new Date(s + 'T00:00:00Z');
  return !isNaN(d.getTime()) && d.toISOString().slice(0, 10) === s;
}

/**
 * Mengesahkan semua peraturan tempahan di bahagian pelayan bagi kedua-dua
 * tempahan tunggal dan setiap sesi di dalam siri tempahan berulang.
 */
function validateBooking_(input, rooms, existing) {
  const b = {
    roomId: String(input.room_id || ''),
    date: String(input.date || ''),
    startTime: String(input.start_time || ''),
    endTime: String(input.end_time || ''),
    title: String(input.title || '').trim(),
    organizer: String(input.organizer || '').trim(),
    dept: String(input.dept || '').trim(),
    attendees: Number(input.attendees),
    notes: String(input.notes || '').trim()
  };
  const fail = (error, code) => ({ error: { ok: false, error: error, code: code } });

  const room = rooms.find(r => String(r.id) === b.roomId);
  if (!room || String(room.status) !== 'active') return fail('Bilik tidak aktif atau sedang diselenggara.');
  if (!isRealDate_(b.date)) return fail('Tarikh tidak sah.');

  const timePattern = /^([01]\d|2[0-3]):[0-5]\d$/;
  if (!timePattern.test(b.startTime) || !timePattern.test(b.endTime)) return fail('Masa tidak sah.');

  const start = timeToMin_(b.startTime);
  const end = timeToMin_(b.endTime);
  if (end <= start) return fail('Masa tamat mestilah selepas masa mula.');
  if (start < OPEN_MIN || end > CLOSE_MIN) {
    return fail('Tempahan hanya dibenarkan dalam waktu operasi bilik.');
  }

  const today = todayStr_();
  if (b.date < today) return fail('Tarikh lampau tidak dibenarkan.');
  if (b.date === today && start < timeToMin_(Utilities.formatDate(new Date(), TZ, 'HH:mm'))) {
    return fail('Masa yang dipilih telah berlalu.');
  }

  if (!b.title || !b.organizer || !b.dept) return fail('Tajuk, penganjur dan jabatan wajib diisi.');
  if (b.title.length > 150 || b.organizer.length > 100 || b.dept.length > 100 || b.notes.length > 500) {
    return fail('Teks terlalu panjang (tajuk 150, penganjur/jabatan 100, catatan 500 aksara).');
  }
  if (!Number.isInteger(b.attendees) || b.attendees < 1) return fail('Bilangan peserta tidak sah.');
  if (b.attendees > Number(room.capacity)) return fail('Bilangan peserta melebihi kapasiti bilik.');
  if (hasTimeConflict_(existing, b.roomId, b.date, b.startTime, b.endTime)) {
    return fail('Slot bertindih pada tarikh ' + b.date + '.', '23P01');
  }

  return { booking: b, room: room };
}

function handleCreateBooking_(actor, body) {
  if (!actor || actor.status !== 'active') {
    return { ok: false, error: 'Akses ditolak. Sila log masuk dengan akaun aktif.' };
  }

  const checked = validateBooking_(body, readTable_('Rooms', { fresh: true }), readTable_('Bookings', { fresh: true }));
  if (checked.error) return checked.error;

  const room = checked.room;
  const { roomId, date: dateStr, startTime, endTime, title, organizer, dept, attendees, notes } = checked.booking;

  const createdByAdmin = isAdminUser_(actor);
  const status = createdByAdmin ? 'confirmed' : 'pending';
  const bookingId = 'BK-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');

  appendRowAsText_(sh, [
    bookingId,
    roomId,
    dateStr,
    startTime,
    endTime,
    title,
    organizer,
    dept,
    attendees,
    notes,
    status,
    actor.id,
    '',
    new Date().toISOString()
  ]);

  writeAudit_(
    actor.name,
    'CREATE_BOOKING',
    bookingId,
    title + ' @ ' + room.name + ' (' + dateStr + ' ' + startTime + '-' + endTime + ') [' + status + ']'
  );

  const bookingInfo = {
    id: bookingId,
    roomId: roomId,
    date: dateStr,
    startTime: startTime,
    endTime: endTime,
    title: title,
    organizer: organizer,
    dept: dept,
    attendees: attendees,
    notes: notes
  };

  if (!createdByAdmin) {
    notifyAdminsNewUserBooking_(actor, room, bookingInfo);
  } else {
    notifyApplicantBookingConfirmed_(actor, room, bookingInfo);
  }

  return { ok: true, id: bookingId, status: status };
}

function handleCreateBookingSeries_(actor, body) {
  if (!isAdminUser_(actor)) {
    return { ok: false, code: '42501', error: 'Akses ditolak: Hanya Admin dan Super Admin dibenarkan.' };
  }

  const rows = Array.isArray(body.rows) ? body.rows : [];
  if (rows.length < 1 || rows.length > MAX_RECURRING_SESSIONS) {
    return {
      ok: false,
      error: 'Bilangan sesi tempahan berulang mestilah antara 1 hingga ' + MAX_RECURRING_SESSIONS + ' sesi.'
    };
  }

  const rooms = readTable_('Rooms', { fresh: true });
  const existing = readTable_('Bookings', { fresh: true }).slice(); // salinan: cache permintaan tidak boleh diubah
  const seriesId = Utilities.getUuid();
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
  const nowIso = new Date().toISOString();

  // Sahkan semua sesi terlebih dahulu (termasuk pertindihan sesama sesi dalam siri yang sama)
  const valid = [];
  for (let i = 0; i < rows.length; i++) {
    const checked = validateBooking_(rows[i] || {}, rooms, existing);
    if (checked.error) return checked.error;
    const b = checked.booking;
    valid.push(b);
    existing.push({
      room_id: b.roomId,
      date: b.date,
      start_time: b.startTime,
      end_time: b.endTime,
      status: 'confirmed'
    });
  }

  // Tulis kesemua baris siri dalam satu operasi pukal (batch write)
  const rowsToInsert = valid.map(b => [
    'BK-' + Utilities.getUuid().slice(0, 8).toUpperCase(),
    b.roomId,
    b.date,
    b.startTime,
    b.endTime,
    b.title,
    b.organizer,
    b.dept,
    b.attendees,
    b.notes,
    'confirmed',
    actor.id,
    seriesId,
    nowIso
  ]);
  appendRowsAsText_(sh, rowsToInsert);

  writeAudit_(
    actor.name,
    'CREATE_BOOKING',
    seriesId,
    'Cipta siri tempahan berulang (' + valid.length + ' sesi disahkan): ' + valid[0].title
  );

  const firstRoom = rooms.find(rm => String(rm.id) === String(valid[0].roomId));
  notifyApplicantSeriesConfirmed_(actor, firstRoom, seriesId, valid.map(b => ({
    room_id: b.roomId,
    date: b.date,
    start_time: b.startTime,
    end_time: b.endTime,
    title: b.title
  })));

  return { ok: true, count: valid.length, series_id: seriesId };
}

function handleSetBookingStatus_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '');
  const status = String(body.status || '');
  if (['confirmed', 'rejected', 'pending'].indexOf(status) === -1) {
    return { ok: false, error: 'Status tidak sah.' };
  }

  const allBookings = readTable_('Bookings', { fresh: true });
  const target = allBookings.find(b => String(b.id) === id);
  if (!target) return { ok: false, error: 'Rekod tempahan tidak ditemui.' };

  const prevStatus = String(target.status || '');

  if (status !== 'rejected') {
    const others = allBookings.filter(b => String(b.id) !== id);
    if (hasTimeConflict_(others, target.room_id, normDate_(target.date), target.start_time, target.end_time)) {
      return {
        ok: false,
        code: '23P01',
        error: 'Tidak dapat menukar status kerana slot bertindih dengan tempahan aktif lain.'
      };
    }
  }

  updateRowCells_('Bookings', target._rowIndex, { status: status });
  const actCode = status === 'confirmed'
    ? 'APPROVE_BOOKING'
    : (status === 'rejected' ? 'REJECT_BOOKING' : 'UPDATE_BOOKING');
  writeAudit_(actor.name, actCode, id, 'Status tempahan "' + target.title + '" ditukar kepada ' + status);

  const shouldNotifyApplicant = (status === 'confirmed' || status === 'rejected') && prevStatus !== status;
  if (shouldNotifyApplicant) {
    const allUsers = readTable_('Users');
    const applicant = allUsers.find(u => String(u.id) === String(target.created_by));
    const rooms = readTable_('Rooms');
    const room = rooms.find(r => String(r.id) === String(target.room_id));

    if (applicant) {
      const bookingInfo = {
        id: String(target.id),
        roomId: String(target.room_id),
        date: normDate_(target.date),
        startTime: normTime_(target.start_time),
        endTime: normTime_(target.end_time),
        title: String(target.title || ''),
        organizer: String(target.organizer || ''),
        dept: String(target.dept || ''),
        attendees: Number(target.attendees) || 1,
        notes: String(target.notes || '')
      };
      if (status === 'confirmed') {
        notifyApplicantBookingConfirmed_(applicant, room, bookingInfo);
      } else {
        notifyApplicantBookingRejected_(applicant, room, bookingInfo, prevStatus);
      }
    }
  }

  return { ok: true };
}

function handleCancelMyBooking_(actor, body) {
  if (!actor || actor.status !== 'active') return { ok: false, error: 'Sila log masuk.' };
  const id = String(body.id || '');
  const allBookings = readTable_('Bookings', { fresh: true });
  const target = allBookings.find(b => String(b.id) === id);
  if (!target) return { ok: false, error: 'Rekod tempahan tidak ditemui.' };

  if (String(target.created_by) !== String(actor.id) && !isAdminUser_(actor)) {
    return { ok: false, code: '42501', error: 'Anda hanya boleh membatalkan tempahan sendiri.' };
  }

  // Sekat pengguna biasa daripada membatalkan mesyuarat pada tarikh lampau atau yang sudah tamat hari ini
  if (!isAdminUser_(actor)) {
    const today = todayStr_();
    const targetDate = normDate_(target.date);
    const nowMin = timeToMin_(Utilities.formatDate(new Date(), TZ, 'HH:mm'));
    if (targetDate < today || (targetDate === today && timeToMin_(target.end_time) <= nowMin)) {
      return { ok: false, error: 'Tempahan yang telah berlalu atau tamat tidak boleh dibatalkan.' };
    }
  }

  updateRowCells_('Bookings', target._rowIndex, { status: 'rejected' });
  writeAudit_(actor.name, 'CANCEL_BOOKING', id, 'Pembatalan tempahan "' + target.title + '"');
  return { ok: true };
}

function handleDeleteBooking_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '');
  const allBookings = readTable_('Bookings', { fresh: true });
  const target = allBookings.find(b => String(b.id) === id);
  if (!target) return { ok: false, error: 'Rekod tempahan tidak ditemui.' };

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
  sh.deleteRow(target._rowIndex);
  invalidateTableCache_('Bookings');
  writeAudit_(actor.name, 'DELETE_BOOKING', id, 'Padam rekod tempahan "' + target.title + '" (' + normDate_(target.date) + ')');
  return { ok: true };
}

function handleCancelBookingSeries_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const seriesId = String(body.series_id || '');
  const fromDate = String(body.from_date || '');
  if (!seriesId || !isRealDate_(fromDate)) return { ok: false, error: 'ID siri dan tarikh mula diperlukan.' };

  const allBookings = readTable_('Bookings', { fresh: true });
  const targets = allBookings.filter(b =>
    String(b.series_id) === seriesId && normDate_(b.date) >= fromDate && String(b.status) !== 'rejected');

  if (targets.length > 0) {
    // Tulis semua perubahan status dalam satu panggilan pukal (bukan satu RPC bagi setiap baris)
    const statusCol = SHEETS_SCHEMA.Bookings.indexOf('status') + 1;
    let minRow = targets[0]._rowIndex;
    let maxRow = targets[0]._rowIndex;
    targets.forEach(b => {
      if (b._rowIndex < minRow) minRow = b._rowIndex;
      if (b._rowIndex > maxRow) maxRow = b._rowIndex;
    });
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
    const range = sh.getRange(minRow, statusCol, maxRow - minRow + 1, 1);
    const values = range.getValues();
    targets.forEach(b => { values[b._rowIndex - minRow][0] = 'rejected'; });
    range.setNumberFormat('@');
    range.setValues(values);
    invalidateTableCache_('Bookings');
    perfMark_('cancelSeriesBatchWrite');

    // Maklumkan kepada pemohon melalui satu e-mel ringkasan (dihantar selepas kunci dilepaskan)
    const applicant = readTable_('Users').find(u => String(u.id) === String(targets[0].created_by));
    const room = readTable_('Rooms').find(r => String(r.id) === String(targets[0].room_id));
    if (applicant) notifyApplicantSeriesCancelled_(applicant, room, seriesId, targets);
  }

  writeAudit_(actor.name, 'CANCEL_BOOKING', seriesId, 'Batalkan ' + targets.length + ' sesi siri bermula ' + fromDate);
  return { ok: true, count: targets.length };
}

function handleDeleteBookingSeries_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const seriesId = String(body.series_id || '');
  const fromDate = String(body.from_date || '');
  if (!seriesId || !isRealDate_(fromDate)) return { ok: false, error: 'ID siri dan tarikh mula diperlukan.' };

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
  const headers = SHEETS_SCHEMA.Bookings;
  const seriesCol = headers.indexOf('series_id');
  const dateCol = headers.indexOf('date');
  const lastRow = sh.getLastRow();
  let deletedCount = 0;

  if (lastRow >= 2) {
    const range = sh.getRange(2, 1, lastRow - 1, headers.length);
    const values = range.getValues();
    const keep = [];
    values.forEach(row => {
      if (String(row[seriesCol]) === seriesId && normDate_(row[dateCol]) >= fromDate) {
        deletedCount++;
      } else {
        keep.push(row);
      }
    });

    if (deletedCount > 0) {
      // Tulis semula baris yang tinggal sekali gus, kemudian buang baris lebihan dengan satu operasi
      if (keep.length > 0) {
        sh.getRange(2, 1, keep.length, headers.length).setValues(keep);
      }
      sh.deleteRows(2 + keep.length, deletedCount);
      invalidateTableCache_('Bookings');
      perfMark_('deleteSeriesRewrite');
    }
  }

  writeAudit_(actor.name, 'DELETE_BOOKING', seriesId, 'Padam ' + deletedCount + ' rekod siri bermula ' + fromDate);
  return { ok: true, count: deletedCount };
}

// ==========================================
// 10. PENGURUSAN BILIK & AKAUN PENGGUNA
// ==========================================

function handleSaveRoom_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '').trim();
  const name = String(body.name || '').trim();
  const location = String(body.location || '').trim();
  const rawCapacity = Number(body.capacity);
  const status = body.status === 'maintenance' ? 'maintenance' : 'active';
  const facilities = JSON.stringify(Array.isArray(body.facilities) ? body.facilities : []);

  if (!name || !location) {
    return { ok: false, error: 'Nama dan lokasi bilik wajib diisi.' };
  }
  if (!Number.isInteger(rawCapacity) || rawCapacity < MIN_ROOM_CAPACITY || rawCapacity > MAX_ROOM_CAPACITY) {
    return {
      ok: false,
      error: 'Kapasiti bilik mestilah nombor bulat antara ' + MIN_ROOM_CAPACITY + ' hingga ' + MAX_ROOM_CAPACITY + ' orang.'
    };
  }

  if (id) {
    const rooms = readTable_('Rooms', { fresh: true });
    const target = rooms.find(r => String(r.id) === id);
    if (!target) return { ok: false, error: 'Rekod bilik tidak ditemui.' };
    updateRowCells_('Rooms', target._rowIndex, {
      name: name,
      location: location,
      capacity: rawCapacity,
      status: status,
      facilities: facilities
    });
    writeAudit_(actor.name, 'UPDATE_ROOM', id, 'Kemaskini bilik "' + name + '" (' + status + ')');
    return { ok: true, id: id };
  } else {
    const newId = 'RM-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Rooms');
    appendRowAsText_(sh, [newId, name, location, rawCapacity, status, facilities, new Date().toISOString()]);
    writeAudit_(actor.name, 'ADD_ROOM', newId, 'Tambah bilik baharu "' + name + '"');
    return { ok: true, id: newId };
  }
}

function handleToggleRoomStatus_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '');
  const rooms = readTable_('Rooms', { fresh: true });
  const target = rooms.find(r => String(r.id) === id);
  if (!target) return { ok: false, error: 'Bilik tidak ditemui.' };

  const nextStatus = String(target.status) === 'active' ? 'maintenance' : 'active';
  updateRowCells_('Rooms', target._rowIndex, { status: nextStatus });
  writeAudit_(actor.name, 'UPDATE_ROOM', id, 'Tukar status bilik "' + target.name + '" kepada ' + nextStatus);
  return { ok: true, status: nextStatus };
}

function handleDeleteRoom_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '');
  const bookings = readTable_('Bookings', { fresh: true });
  if (bookings.some(b => String(b.room_id) === id)) {
    return { ok: false, code: '23503', error: 'Bilik ini mempunyai rekod tempahan. Tukar kepada Penyelenggaraan.' };
  }

  const rooms = readTable_('Rooms', { fresh: true });
  const target = rooms.find(r => String(r.id) === id);
  if (!target) return { ok: false, error: 'Bilik tidak ditemui.' };

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Rooms');
  sh.deleteRow(target._rowIndex);
  invalidateTableCache_('Rooms');
  writeAudit_(actor.name, 'DELETE_ROOM', id, 'Padam bilik "' + target.name + '"');
  return { ok: true };
}

function handleAdminCreateUser_(token, body) {
  // Pra-semakan di luar kunci (elak hash kata laluan untuk pemanggil tanpa kebenaran)
  const preActor = getUserByToken_(token);
  if (!isAdminUser_(preActor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  if (String(preActor.must_change_password) === '1') {
    return { ok: false, code: 'PASSWORD_CHANGE_REQUIRED', error: 'Sila tukar kata laluan sementara anda sebelum meneruskan.' };
  }

  const name = String(body.name || '').trim();
  const email = String(body.email || '').trim().toLowerCase();
  const dept = String(body.dept || '').trim();

  if (!name || !email || !dept || !isValidEmail_(email)) {
    return { ok: false, error: 'Maklumat tidak lengkap atau e-mel tidak sah.' };
  }
  if (email.length > 150 || name.length > 100 || dept.length > 100) {
    return { ok: false, error: 'Maklumat terlalu panjang.' };
  }

  const knownUsers = readTable_('Users');
  if (knownUsers.some(u => String(u.email).trim().toLowerCase() === email)) {
    return { ok: false, error: 'E-mel ini telah wujud dalam sistem.' };
  }

  // Kata laluan sementara dijana automatik; hash dikira DI LUAR kunci.
  // Semakan peranan & pendua dibuat semula di dalam kunci.
  const tempPassword = generateTempPassword_();
  const passwordHash = hashPassword_(tempPassword);
  perfMark_('adminCreateUserHash');

  return withAuthWriteLock_(token, actor => {
    if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
    const users = readTable_('Users');
    if (users.some(u => String(u.email).trim().toLowerCase() === email)) {
      return { ok: false, error: 'E-mel ini telah wujud dalam sistem.' };
    }

    const newId = Utilities.getUuid();
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
    appendRowAsText_(sh, [
      newId,
      name,
      email,
      passwordHash,
      dept,
      'user',
      'active',
      '',
      '',
      new Date().toISOString(),
      '1'
    ]);

    writeAudit_(actor.name, 'ADD_USER', newId, 'Pentadbir cipta & aktifkan akaun User: ' + name + ' (' + email + ')');

    // E-mel makluman kepada pengguna baharu berserta kata laluan sementara (dihantar selepas kunci dilepaskan)
    notifyNewUserAccountCreated_({ name: name, email: email, dept: dept, tempPassword: tempPassword });

    return { ok: true, id: newId };
  });
}

function handleSetAccount_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const targetId = String(body.id || '');
  const nextRole = String(body.role || 'user');
  const nextStatus = String(body.status || 'active');

  if (String(actor.id) === targetId) {
    return { ok: false, error: 'Anda tidak boleh mengubah peranan atau status akaun sendiri.' };
  }

  if (['user', 'admin', 'super_admin'].indexOf(nextRole) === -1 || ['pending', 'active', 'inactive'].indexOf(nextStatus) === -1) {
    return { ok: false, error: 'Peranan atau status tidak sah.' };
  }

  const users = readTable_('Users');
  const target = users.find(u => String(u.id) === targetId);
  if (!target) return { ok: false, error: 'Akaun tidak ditemui.' };

  const isSuper = String(actor.role) === 'super_admin';
  if (!isSuper && (String(target.role) !== 'user' || nextRole !== 'user')) {
    return { ok: false, code: '42501', error: 'Hanya Super Admin boleh mengurus peranan Pentadbir.' };
  }

  const wasPendingApproved = String(target.status) === 'pending' && nextStatus === 'active';

  const patch = { role: nextRole, status: nextStatus };
  if (nextStatus !== 'active') {
    patch.token = '';
    patch.token_expiry = '';
  }
  updateRowCells_('Users', target._rowIndex, patch);

  const actCode = wasPendingApproved
    ? 'APPROVE_USER'
    : (nextRole === 'user' ? 'UPDATE_USER' : 'UPDATE_ADMIN');
  writeAudit_(actor.name, actCode, targetId, 'Kemaskini akaun ' + target.email + ' -> role: ' + nextRole + ', status: ' + nextStatus);

  // E-mel kelulusan hanya apabila akaun pending diaktifkan (dihantar selepas kunci dilepaskan)
  if (wasPendingApproved) {
    notifyApplicantAccountApproved_({
      name: String(target.name || ''),
      email: String(target.email || ''),
      dept: String(target.dept || '')
    });
  }
  return { ok: true };
}

// ==========================================
// 11. ALAT UKUR PRESTASI (JALANKAN MANUAL DI EDITOR)
// ==========================================

/**
 * Jalankan benchmark() dari editor Apps Script untuk merekod masa (ms):
 * bacaan jadual, hash/verify kata laluan (v2 & legacy), updateRowCells_, append,
 * operasi pukal 52 baris (tulis status + padam siri), dan saiz payload getInitData.
 * Tidak mengubah data sebenar: operasi tulis menggunakan helaian sementara yang dipadam semula.
 */
function benchmark() {
  beginRequest_('benchmark');
  const timeIt = fn => {
    const start = Date.now();
    const result = fn();
    return { ms: Date.now() - start, result: result };
  };
  const log = (label, ms, extra) => Logger.log('benchmark %s: %d ms%s', label, ms, extra ? ' | ' + extra : '');

  initSheetsIfNeeded_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1) Bacaan setiap jadual sebenar (ukuran saiz data semasa)
  Object.keys(SHEETS_SCHEMA).forEach(name => {
    const sh = ss.getSheetByName(name);
    const rows = sh ? Math.max(0, sh.getLastRow() - 1) : 0;
    requestTableCache_ = {};
    const r = timeIt(() => readTable_(name, { fresh: true }));
    log('readTable ' + name, r.ms, rows + ' baris');
  });

  // 2) Hash & verify kata laluan (algoritma sebenar: v2 1000 iterasi + legacy)
  const hashed = timeIt(() => hashPassword_('benchmark-password-123'));
  log('hashPassword_ (v2, ' + HASH_ITERATIONS + ' iterasi)', hashed.ms);
  const verified = timeIt(() => verifyPassword_('benchmark-password-123', hashed.result));
  log('verifyPassword_ (v2)', verified.ms, 'ok=' + verified.result);
  const legacyHash = sha256Hex_(LEGACY_PASSWORD_SALT + 'benchmark-password-123');
  const legacy = timeIt(() => verifyPassword_('benchmark-password-123', legacyHash));
  log('verifyPassword_ (legacy)', legacy.ms, 'ok=' + legacy.result);

  // 3) Tulis semula nilai teks yang sama pada baris pertama Rooms (updateRowCells_)
  const roomsSh = ss.getSheetByName('Rooms');
  if (roomsSh && roomsSh.getLastRow() >= 2) {
    const firstRoom = readTable_('Rooms', { fresh: true })[0];
    if (firstRoom) {
      const r = timeIt(() => updateRowCells_('Rooms', firstRoom._rowIndex, {
        location: String(firstRoom.location)
      }));
      log('updateRowCells_ (1 sel)', r.ms);
    }
  }

  // 4) Operasi pukal pada helaian sementara (append 1 & 52 baris, tulis status, padam siri)
  const tempName = '__BenchmarkTemp_' + Date.now();
  let tempSh = null;
  try {
    tempSh = ss.insertSheet(tempName);
    const headers = SHEETS_SCHEMA.Bookings;
    tempSh.getRange(1, 1, 1, headers.length).setValues([headers]);
    const sampleRow = ['BK-BENCH', 'RM-1', '2031-01-01', '09:00', '10:00', 'Bench', 'Org', 'Dept', 2, '', 'confirmed', 'U', '', '2026-01-01T00:00:00.000Z'];
    const a1 = timeIt(() => appendRowAsText_(tempSh, sampleRow));
    log('append 1 baris', a1.ms);

    const rows52 = [];
    for (let i = 0; i < 52; i++) {
      const row = sampleRow.slice();
      row[0] = 'BK-S' + i;
      row[12] = 'SER-BENCH';
      rows52.push(row);
    }
    const a52 = timeIt(() => appendRowsAsText_(tempSh, rows52));
    log('append 52 baris (satu pukal)', a52.ms);

    const bStatus = timeIt(() => {
      const rng = tempSh.getRange(2, 11, 53, 1);
      const vals = rng.getValues();
      for (let i = 0; i < vals.length; i++) if (i > 0) vals[i][0] = 'rejected';
      rng.setNumberFormat('@');
      rng.setValues(vals);
    });
    log('tulis status 52 baris (satu pukal)', bStatus.ms);

    const bDelete = timeIt(() => {
      const lastRow = tempSh.getLastRow();
      const vals = tempSh.getRange(2, 1, lastRow - 1, headers.length).getValues();
      const keep = vals.filter(row => String(row[12]) !== 'SER-BENCH');
      if (keep.length > 0) tempSh.getRange(2, 1, keep.length, headers.length).setValues(keep);
      const deleted = vals.length - keep.length;
      if (deleted > 0) tempSh.deleteRows(2 + keep.length, deleted);
    });
    log('padam 52 baris siri (tulis semula + deleteRows)', bDelete.ms);
  } finally {
    if (tempSh) ss.deleteSheet(tempSh);
    requestTableCache_ = {};
  }

  // 5) Saiz payload & masa getInitData awam
  const initPublic = timeIt(() => handleGetInitData_(null));
  const payload = JSON.stringify(initPublic.result);
  log('getInitData(awam)', initPublic.ms,
    'payload=' + Math.round(payload.length / 1024) + ' KB, ' + initPublic.result.bookings.length + ' tempahan, ' + initPublic.result.rooms.length + ' bilik');

  // Bersihkan cache supaya bacaan seterusnya tidak menggunakan sisa benchmark
  requestTableCache_ = {};
  mailQuotaRemaining_ = null;
  perfState_ = null;
}