/**
 * e-Bilik — Backend Google Sheets (Google Apps Script Web App)
 * Dilengkapi Pangkalan Data Automatik, LockService & Notifikasi E-mel (MailApp)
 *
 * Helaian (Tabs) dijana secara automatik:
 * 1. Rooms
 * 2. Bookings
 * 3. Users
 * 4. AuditLog
 */

const TZ = 'Asia/Kuala_Lumpur';
const PASSWORD_SALT = 'eBilik_GS_Salt_v1_2026';
const TOKEN_TTL_MS = 7 * 24 * 60 * 60 * 1000; // Sesi sah selama 7 hari
const SYSTEM_NAME = 'e-Bilik — Sistem Tempahan Bilik Mesyuarat';

const SHEETS_SCHEMA = {
  Rooms: ['id', 'name', 'location', 'capacity', 'status', 'facilities', 'created_at'],
  Bookings: ['id', 'room_id', 'date', 'start_time', 'end_time', 'title', 'organizer', 'dept', 'attendees', 'notes', 'status', 'created_by', 'series_id', 'created_at'],
  Users: ['id', 'name', 'email', 'password_hash', 'dept', 'role', 'status', 'token', 'token_expiry', 'created_at'],
  AuditLog: ['id', 'timestamp', 'actor', 'action', 'booking_id', 'detail']
};

/**
 * Jalankan fungsi ini sekali di dalam editor Apps Script (pilih testEmailPermission -> klik Run)
 * untuk meluluskan kebenaran penghantaran e-mel (MailApp).
 */
function testEmailPermission() {
  const baki = MailApp.getRemainingDailyQuota();
  Logger.log('Kebenaran e-mel aktif. Baki kuota harian Google MailApp: ' + baki + ' e-mel.');
}

function doGet(e) {
  initSheetsIfNeeded_();
  return jsonResponse_({
    ok: true,
    service: 'e-Bilik Google Sheets API (Email Enabled)',
    timestamp: new Date().toISOString()
  });
}

function doPost(e) {
  try {
    initSheetsIfNeeded_();
    const body = e && e.postData && e.postData.contents ? JSON.parse(e.postData.contents) : {};
    const action = String(body.action || '');
    const token = String(body.token || '');
    const actor = getUserByToken_(token);

    switch (action) {
      case 'getInitData':
        return jsonResponse_(handleGetInitData_(actor));
      case 'login':
        return jsonResponse_(handleLogin_(body));
      case 'signup':
        return jsonResponse_(handleSignup_(body));
      case 'logout':
        return jsonResponse_(handleLogout_(actor));
      case 'changePassword':
        return jsonResponse_(handleChangePassword_(actor, body));
      case 'forgotPassword':
        return jsonResponse_(handleForgotPassword_(body));
      case 'createBooking':
        return jsonResponse_(withWriteLock_(() => handleCreateBooking_(actor, body)));
      case 'createBookingSeries':
        return jsonResponse_(withWriteLock_(() => handleCreateBookingSeries_(actor, body)));
      case 'setBookingStatus':
        return jsonResponse_(withWriteLock_(() => handleSetBookingStatus_(actor, body)));
      case 'cancelMyBooking':
        return jsonResponse_(withWriteLock_(() => handleCancelMyBooking_(actor, body)));
      case 'deleteBooking':
        return jsonResponse_(withWriteLock_(() => handleDeleteBooking_(actor, body)));
      case 'cancelBookingSeries':
        return jsonResponse_(withWriteLock_(() => handleCancelBookingSeries_(actor, body)));
      case 'deleteBookingSeries':
        return jsonResponse_(withWriteLock_(() => handleDeleteBookingSeries_(actor, body)));
      case 'saveRoom':
        return jsonResponse_(withWriteLock_(() => handleSaveRoom_(actor, body)));
      case 'toggleRoomStatus':
        return jsonResponse_(withWriteLock_(() => handleToggleRoomStatus_(actor, body)));
      case 'deleteRoom':
        return jsonResponse_(withWriteLock_(() => handleDeleteRoom_(actor, body)));
      case 'adminCreateUser':
        return jsonResponse_(withWriteLock_(() => handleAdminCreateUser_(actor, body)));
      case 'setAccount':
        return jsonResponse_(withWriteLock_(() => handleSetAccount_(actor, body)));
      default:
        return jsonResponse_({ ok: false, error: 'Tindakan API tidak dikenali: ' + action });
    }
  } catch (err) {
    return jsonResponse_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

// ==========================================
// INISIALISASI HELAIAN & DATA ASAL
// ==========================================
function initSheetsIfNeeded_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS_SCHEMA).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) {
      sh = ss.insertSheet(name);
      const headers = SHEETS_SCHEMA[name];
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });

  // Cipta Super Admin asal sekiranya tab Users masih kosong
  const usersSheet = ss.getSheetByName('Users');
  if (usersSheet.getLastRow() < 2) {
    const nowIso = new Date().toISOString();
    appendRowAsText_(usersSheet, [
      Utilities.getUuid(),
      'Super Pentadbir',
      'admin@ebilik.my',
      hashPassword_('Admin1234!'),
      'Pentadbiran Sistem',
      'super_admin',
      'active',
      '',
      '',
      nowIso
    ]);
  }

  // Cipta bilik contoh asal sekiranya tab Rooms masih kosong
  const roomsSheet = ss.getSheetByName('Rooms');
  if (roomsSheet.getLastRow() < 2) {
    const nowIso = new Date().toISOString();
    const seedRooms = [
      [Utilities.getUuid(), 'Bilik Mesyuarat Utama', 'Aras 3, Blok A', 24, 'active', JSON.stringify(['Projektor 4K', 'Sidang Video', 'Wi-Fi', 'Papan Putih']), nowIso],
      [Utilities.getUuid(), 'Bilik Perbincangan Seri', 'Aras 2, Blok A', 10, 'active', JSON.stringify(['TV Pintar', 'Wi-Fi', 'Papan Putih']), nowIso]
    ];
    seedRooms.forEach(r => appendRowAsText_(roomsSheet, r));
  }
}

// ==========================================
// UTILITI BACA / TULIS GOOGLE SHEET
// ==========================================
function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function withWriteLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function hashPassword_(plain) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    PASSWORD_SALT + String(plain),
    Utilities.Charset.UTF_8
  );
  return raw.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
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

function readTable_(sheetName) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() < 2) return [];
  const headers = SHEETS_SCHEMA[sheetName];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
  return values.map((row, idx) => {
    const obj = { _rowIndex: idx + 2 };
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

function appendRowAsText_(sheet, rowArr) {
  const nextRow = sheet.getLastRow() + 1;
  const range = sheet.getRange(nextRow, 1, 1, rowArr.length);
  range.setNumberFormat('@');
  range.setValues([rowArr.map(v => v === null || v === undefined ? '' : String(v))]);
}

function updateRowCells_(sheetName, rowIndex, patchObj) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const headers = SHEETS_SCHEMA[sheetName];
  Object.keys(patchObj).forEach(key => {
    const colIdx = headers.indexOf(key) + 1;
    if (colIdx > 0) {
      const cell = sh.getRange(rowIndex, colIdx);
      cell.setNumberFormat('@');
      cell.setValue(patchObj[key] === null || patchObj[key] === undefined ? '' : String(patchObj[key]));
    }
  });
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
// SERVIS NOTIFIKASI E-MEL (MAILAPP)
// ==========================================
function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(email || '').trim());
}

function sendEmailSafe_(mailOptions, bookingId) {
  try {
    if (MailApp.getRemainingDailyQuota() < 1) {
      writeAudit_('Sistem E-mel', 'EMAIL_SKIPPED', bookingId || '-', 'Kuota harian MailApp telah habis.');
      return false;
    }
    MailApp.sendEmail(Object.assign({ name: 'Sistem e-Bilik' }, mailOptions));
    return true;
  } catch (err) {
    writeAudit_('Sistem E-mel', 'EMAIL_ERROR', bookingId || '-', 'Gagal hantar e-mel: ' + (err && err.message ? err.message : String(err)));
    return false;
  }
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
 * 1. Maklumkan kepada semua Admin & Super Admin aktif apabila USER BIASA membuat tempahan baharu.
 *    (Tempahan oleh Admin atau Super Admin dikecualikan).
 */
function notifyAdminsNewUserBooking_(actor, room, bookingInfo) {
  const allUsers = readTable_('Users');
  const adminEmails = [];

  allUsers.forEach(u => {
    const role = String(u.role || '');
    const status = String(u.status || '');
    const email = String(u.email || '').trim().toLowerCase();
    if (status === 'active' && (role === 'admin' || role === 'super_admin') && isValidEmail_(email)) {
      if (adminEmails.indexOf(email) === -1 && email !== 'admin@ebilik.my') {
        adminEmails.push(email);
      }
    }
  });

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
 * 2. Hantar e-mel pengesahan kepada PEMOHON apabila tempahan disahkan (status = confirmed).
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
 * 3. E-mel ringkasan kepada pemohon bagi Siri Tempahan Berulang (1 e-mel untuk keseluruhan siri).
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

// ==========================================
// PENGESAHAN SESI & PENGGUNA
// ==========================================
function getUserByToken_(token) {
  if (!token) return null;
  const users = readTable_('Users');
  const now = Date.now();
  const found = users.find(u => String(u.token) === token && Number(u.token_expiry || 0) > now);
  return found || null;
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
    status: String(u.status)
  };
}

function handleLogin_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  const password = String(body.password || '');
  if (!email || !password) return { ok: false, error: 'Sila masukkan e-mel dan kata laluan.' };

  const users = readTable_('Users');
  const user = users.find(u => String(u.email).trim().toLowerCase() === email);
  if (!user || String(user.password_hash) !== hashPassword_(password)) {
    return { ok: false, error: 'E-mel atau kata laluan tidak sah.' };
  }

  const token = Utilities.getUuid();
  const expiry = String(Date.now() + TOKEN_TTL_MS);
  updateRowCells_('Users', user._rowIndex, { token: token, token_expiry: expiry });

  return {
    ok: true,
    token: token,
    profile: sanitizeProfile_(user)
  };
}

function handleSignup_(body) {
  const name = String(body.name || '').trim();
  const dept = String(body.dept || '').trim();
  const email = String(body.email || '').trim().toLowerCase();
  const password = String(body.password || '');

  if (!name || !dept || !email || password.length < 8) {
    return { ok: false, error: 'Sila lengkapkan semua maklumat (kata laluan min. 8 aksara).' };
  }

  const users = readTable_('Users');
  if (users.some(u => String(u.email).trim().toLowerCase() === email)) {
    return { ok: false, error: 'E-mel ini telah didaftarkan.' };
  }

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const newId = Utilities.getUuid();
  const token = Utilities.getUuid();
  const expiry = String(Date.now() + TOKEN_TTL_MS);

  appendRowAsText_(sh, [
    newId,
    name,
    email,
    hashPassword_(password),
    dept,
    'user',
    'pending',
    token,
    expiry,
    new Date().toISOString()
  ]);

  writeAudit_(name + ' (' + email + ')', 'ADD_USER', '-', 'Pendaftaran kendiri akaun baharu (status: pending)');

  return {
    ok: true,
    token: token,
    profile: { id: newId, name: name, email: email, dept: dept, role: 'user', status: 'pending' }
  };
}

function handleLogout_(actor) {
  if (actor) {
    updateRowCells_('Users', actor._rowIndex, { token: '', token_expiry: '' });
  }
  return { ok: true };
}

function handleChangePassword_(actor, body) {
  if (!actor) return { ok: false, error: 'Sesi tamat. Sila log masuk semula.' };
  const newPass = String(body.newPassword || '');
  if (newPass.length < 8) return { ok: false, error: 'Kata laluan baharu mestilah sekurang-kurangnya 8 aksara.' };

  updateRowCells_('Users', actor._rowIndex, { password_hash: hashPassword_(newPass) });
  return { ok: true };
}

function handleForgotPassword_(body) {
  const email = String(body.email || '').trim().toLowerCase();
  if (!email) return { ok: false, error: 'Masukkan alamat e-mel anda.' };

  const users = readTable_('Users');
  const user = users.find(u => String(u.email).trim().toLowerCase() === email);
  if (!user) return { ok: true };

  const tempPass = 'Eb' + Math.random().toString(36).slice(2, 8) + '!';
  updateRowCells_('Users', user._rowIndex, { password_hash: hashPassword_(tempPass), token: '', token_expiry: '' });

  sendEmailSafe_({
    to: user.email,
    subject: 'Tetapan Semula Kata Laluan e-Bilik',
    body: 'Assalamualaikum & Salam Sejahtera ' + user.name + ',\n\n' +
          'Kata laluan sementara baharu anda bagi Sistem e-Bilik ialah:\n\n' +
          tempPass + '\n\n' +
          'Sila log masuk dan tukar kata laluan anda melalui butang "Kata Laluan" di bar atas.\n'
  }, '-');

  writeAudit_(user.email, 'UPDATE_USER', '-', 'Tetapan semula kata laluan sementara melalui e-mel');
  return { ok: true };
}

// ==========================================
// PEMUATAN DATA (AWAM, USER & ADMIN)
// ==========================================
function handleGetInitData_(actor) {
  const active = !!(actor && actor.status === 'active');
  const admin = isAdminUser_(actor);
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

  const allBookings = readTable_('Bookings').map(b => ({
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

  const visibleBookings = active
    ? allBookings
    : allBookings.filter(b => b.status === 'confirmed' && b.date >= bounds.start && b.date <= bounds.end);

  let profiles = [];
  let auditLogs = [];

  if (admin) {
    profiles = readTable_('Users')
      .map(sanitizeProfile_)
      .sort((a, b) => a.name.localeCompare(b.name));

    auditLogs = readTable_('AuditLog')
      .map(l => ({
        id: String(l.id),
        timestamp: String(l.timestamp),
        actor: String(l.actor),
        action: String(l.action),
        booking_id: String(l.booking_id),
        detail: String(l.detail)
      }))
      .reverse()
      .slice(0, 500);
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
// PENGURUSAN TEMPAHAN & SIRI BERULANG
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

function handleCreateBooking_(actor, body) {
  if (!actor || actor.status !== 'active') {
    return { ok: false, error: 'Akses ditolak. Sila log masuk dengan akaun aktif.' };
  }

  const roomId = String(body.room_id || '');
  const dateStr = normDate_(body.date);
  const startTime = normTime_(body.start_time);
  const endTime = normTime_(body.end_time);
  const title = String(body.title || '').trim();
  const organizer = String(body.organizer || '').trim();
  const dept = String(body.dept || '').trim();
  const attendees = Number(body.attendees) || 1;
  const notes = String(body.notes || '').trim();

  const rooms = readTable_('Rooms');
  const room = rooms.find(r => String(r.id) === roomId);
  if (!room || String(room.status) !== 'active') {
    return { ok: false, error: 'Bilik tidak aktif atau sedang diselenggara.' };
  }
  if (dateStr < todayStr_()) {
    return { ok: false, error: 'Tarikh lampau tidak dibenarkan.' };
  }
  if (timeToMin_(endTime) <= timeToMin_(startTime)) {
    return { ok: false, error: 'Masa tamat mestilah selepas masa mula.' };
  }
  if (attendees > Number(room.capacity)) {
    return { ok: false, error: 'Bilangan peserta melebihi kapasiti bilik.' };
  }

  const allBookings = readTable_('Bookings');
  if (hasTimeConflict_(allBookings, roomId, dateStr, startTime, endTime)) {
    return { ok: false, code: '23P01', error: 'Slot ini baru sahaja ditempah atau bertindih.' };
  }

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

  writeAudit_(actor.name, 'CREATE_BOOKING', bookingId, title + ' @ ' + room.name + ' (' + dateStr + ' ' + startTime + '-' + endTime + ') [' + status + ']');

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
    // Tempahan baharu oleh USER BIASA sahaja -> maklumkan kepada semua Admin & Super Admin
    notifyAdminsNewUserBooking_(actor, room, bookingInfo);
  } else {
    // Tempahan oleh Admin/Super Admin terus disahkan -> e-mel pengesahan kepada pemohon sahaja
    notifyApplicantBookingConfirmed_(actor, room, bookingInfo);
  }

  return { ok: true, id: bookingId, status: status };
}

function handleCreateBookingSeries_(actor, body) {
  if (!isAdminUser_(actor)) {
    return { ok: false, code: '42501', error: 'Akses ditolak: Hanya Admin dan Super Admin dibenarkan.' };
  }

  const rows = Array.isArray(body.rows) ? body.rows : [];
  if (rows.length < 1 || rows.length > 52) {
    return { ok: false, error: 'Bilangan sesi tempahan berulang mestilah antara 1 hingga 52 sesi.' };
  }

  const rooms = readTable_('Rooms');
  const allBookings = readTable_('Bookings');
  const seriesId = String(body.series_id || Utilities.getUuid());
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
  const nowIso = new Date().toISOString();

  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const room = rooms.find(rm => String(rm.id) === String(r.room_id));
    if (!room || String(room.status) !== 'active') {
      return { ok: false, error: 'Bilik tidak aktif atau tidak sah.' };
    }
    const dStr = normDate_(r.date);
    const sTime = normTime_(r.start_time);
    const eTime = normTime_(r.end_time);
    if (hasTimeConflict_(allBookings, r.room_id, dStr, sTime, eTime)) {
      return { ok: false, code: '23P01', error: 'Pertindihan dikesan pada tarikh ' + dStr + '.' };
    }
  }

  rows.forEach(r => {
    const bookingId = 'BK-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    appendRowAsText_(sh, [
      bookingId,
      r.room_id,
      normDate_(r.date),
      normTime_(r.start_time),
      normTime_(r.end_time),
      String(r.title || '').trim(),
      String(r.organizer || '').trim(),
      String(r.dept || '').trim(),
      Number(r.attendees) || 1,
      String(r.notes || '').trim(),
      'confirmed',
      actor.id,
      seriesId,
      nowIso
    ]);
  });

  writeAudit_(actor.name, 'CREATE_BOOKING', seriesId, 'Cipta siri tempahan berulang (' + rows.length + ' sesi disahkan): ' + (rows[0].title || ''));

  const firstRoom = rooms.find(rm => String(rm.id) === String(rows[0].room_id));
  notifyApplicantSeriesConfirmed_(actor, firstRoom, seriesId, rows);

  return { ok: true, count: rows.length, series_id: seriesId };
}

function handleSetBookingStatus_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '');
  const status = String(body.status || '');
  if (['confirmed', 'rejected', 'pending'].indexOf(status) === -1) {
    return { ok: false, error: 'Status tidak sah.' };
  }

  const allBookings = readTable_('Bookings');
  const target = allBookings.find(b => String(b.id) === id);
  if (!target) return { ok: false, error: 'Rekod tempahan tidak ditemui.' };

  const prevStatus = String(target.status || '');

  if (status === 'confirmed') {
    const others = allBookings.filter(b => String(b.id) !== id);
    if (hasTimeConflict_(others, target.room_id, normDate_(target.date), target.start_time, target.end_time)) {
      return { ok: false, code: '23P01', error: 'Tidak dapat meluluskan kerana slot bertindih dengan tempahan aktif lain.' };
    }
  }

  updateRowCells_('Bookings', target._rowIndex, { status: status });
  const actCode = status === 'confirmed' ? 'APPROVE_BOOKING' : 'REJECT_BOOKING';
  writeAudit_(actor.name, actCode, id, 'Status tempahan "' + target.title + '" ditukar kepada ' + status);

  // Hantar e-mel pengesahan kepada PEMOHON asal apabila status bertukar kepada confirmed
  if (status === 'confirmed' && prevStatus !== 'confirmed') {
    const allUsers = readTable_('Users');
    const applicant = allUsers.find(u => String(u.id) === String(target.created_by));
    const rooms = readTable_('Rooms');
    const room = rooms.find(r => String(r.id) === String(target.room_id));

    if (applicant) {
      notifyApplicantBookingConfirmed_(applicant, room, {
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
      });
    }
  }

  return { ok: true };
}

function handleCancelMyBooking_(actor, body) {
  if (!actor || actor.status !== 'active') return { ok: false, error: 'Sila log masuk.' };
  const id = String(body.id || '');
  const allBookings = readTable_('Bookings');
  const target = allBookings.find(b => String(b.id) === id);
  if (!target) return { ok: false, error: 'Rekod tempahan tidak ditemui.' };
  if (String(target.created_by) !== String(actor.id) && !isAdminUser_(actor)) {
    return { ok: false, code: '42501', error: 'Anda hanya boleh membatalkan tempahan sendiri.' };
  }

  updateRowCells_('Bookings', target._rowIndex, { status: 'rejected' });
  writeAudit_(actor.name, 'CANCEL_BOOKING', id, 'Pembatalan tempahan "' + target.title + '"');
  return { ok: true };
}

function handleDeleteBooking_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '');
  const allBookings = readTable_('Bookings');
  const target = allBookings.find(b => String(b.id) === id);
  if (!target) return { ok: false, error: 'Rekod tempahan tidak ditemui.' };

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');
  sh.deleteRow(target._rowIndex);
  writeAudit_(actor.name, 'DELETE_BOOKING', id, 'Padam rekod tempahan "' + target.title + '" (' + normDate_(target.date) + ')');
  return { ok: true };
}

function handleCancelBookingSeries_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const seriesId = String(body.series_id || '');
  const fromDate = normDate_(body.from_date);
  const allBookings = readTable_('Bookings');
  let count = 0;

  allBookings.forEach(b => {
    if (String(b.series_id) === seriesId && normDate_(b.date) >= fromDate && String(b.status) !== 'rejected') {
      updateRowCells_('Bookings', b._rowIndex, { status: 'rejected' });
      count++;
    }
  });

  writeAudit_(actor.name, 'CANCEL_BOOKING', seriesId, 'Batalkan ' + count + ' sesi siri bermula ' + fromDate);
  return { ok: true, count: count };
}

function handleDeleteBookingSeries_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const seriesId = String(body.series_id || '');
  const fromDate = normDate_(body.from_date);
  const allBookings = readTable_('Bookings');
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Bookings');

  const toDelete = allBookings
    .filter(b => String(b.series_id) === seriesId && normDate_(b.date) >= fromDate)
    .sort((a, b) => b._rowIndex - a._rowIndex);

  toDelete.forEach(b => sh.deleteRow(b._rowIndex));
  writeAudit_(actor.name, 'DELETE_BOOKING', seriesId, 'Padam ' + toDelete.length + ' rekod siri bermula ' + fromDate);
  return { ok: true, count: toDelete.length };
}

// ==========================================
// PENGURUSAN BILIK & AKAUN
// ==========================================
function handleSaveRoom_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '').trim();
  const name = String(body.name || '').trim();
  const location = String(body.location || '').trim();
  const capacity = Math.max(2, Number(body.capacity) || 10);
  const status = body.status === 'maintenance' ? 'maintenance' : 'active';
  const facilities = JSON.stringify(Array.isArray(body.facilities) ? body.facilities : []);

  if (!name || !location) return { ok: false, error: 'Nama dan lokasi bilik wajib diisi.' };

  if (id) {
    const rooms = readTable_('Rooms');
    const target = rooms.find(r => String(r.id) === id);
    if (!target) return { ok: false, error: 'Rekod bilik tidak ditemui.' };
    updateRowCells_('Rooms', target._rowIndex, {
      name: name,
      location: location,
      capacity: capacity,
      status: status,
      facilities: facilities
    });
    writeAudit_(actor.name, 'UPDATE_ROOM', id, 'Kemaskini bilik "' + name + '" (' + status + ')');
    return { ok: true, id: id };
  } else {
    const newId = 'RM-' + Utilities.getUuid().slice(0, 8).toUpperCase();
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Rooms');
    appendRowAsText_(sh, [newId, name, location, capacity, status, facilities, new Date().toISOString()]);
    writeAudit_(actor.name, 'ADD_ROOM', newId, 'Tambah bilik baharu "' + name + '"');
    return { ok: true, id: newId };
  }
}

function handleToggleRoomStatus_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const id = String(body.id || '');
  const rooms = readTable_('Rooms');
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
  const bookings = readTable_('Bookings');
  if (bookings.some(b => String(b.room_id) === id)) {
    return { ok: false, code: '23503', error: 'Bilik ini mempunyai rekod tempahan. Tukar kepada Penyelenggaraan.' };
  }

  const rooms = readTable_('Rooms');
  const target = rooms.find(r => String(r.id) === id);
  if (!target) return { ok: false, error: 'Bilik tidak ditemui.' };

  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Rooms');
  sh.deleteRow(target._rowIndex);
  writeAudit_(actor.name, 'DELETE_ROOM', id, 'Padam bilik "' + target.name + '"');
  return { ok: true };
}

function handleAdminCreateUser_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const name = String(body.name || '').trim();
  const email = String(body.email || '').trim().toLowerCase();
  const dept = String(body.dept || '').trim();
  const password = String(body.password || '');

  if (!name || !email || !dept || password.length < 8) {
    return { ok: false, error: 'Maklumat tidak lengkap atau kata laluan kurang 8 aksara.' };
  }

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
    hashPassword_(password),
    dept,
    'user',
    'active',
    '',
    '',
    new Date().toISOString()
  ]);

  writeAudit_(actor.name, 'ADD_USER', newId, 'Pentadbir cipta & aktifkan akaun User: ' + name + ' (' + email + ')');
  return { ok: true, id: newId };
}

function handleSetAccount_(actor, body) {
  if (!isAdminUser_(actor)) return { ok: false, code: '42501', error: 'Akses ditolak.' };
  const targetId = String(body.id || '');
  const nextRole = String(body.role || 'user');
  const nextStatus = String(body.status || 'active');

  if (String(actor.id) === targetId) {
    return { ok: false, error: 'Anda tidak boleh mengubah peranan atau status akaun sendiri.' };
  }

  const users = readTable_('Users');
  const target = users.find(u => String(u.id) === targetId);
  if (!target) return { ok: false, error: 'Akaun tidak ditemui.' };

  const isSuper = String(actor.role) === 'super_admin';
  if (!isSuper && (String(target.role) !== 'user' || nextRole !== 'user')) {
    return { ok: false, code: '42501', error: 'Hanya Super Admin boleh mengurus peranan Pentadbir.' };
  }

  const patch = { role: nextRole, status: nextStatus };
  if (nextStatus !== 'active') {
    patch.token = '';
    patch.token_expiry = '';
  }
  updateRowCells_('Users', target._rowIndex, patch);

  const actCode = (String(target.status) === 'pending' && nextStatus === 'active')
    ? 'APPROVE_USER'
    : (nextRole === 'user' ? 'UPDATE_USER' : 'UPDATE_ADMIN');
  writeAudit_(actor.name, actCode, targetId, 'Kemaskini akaun ' + target.email + ' -> role: ' + nextRole + ', status: ' + nextStatus);
  return { ok: true };
}
