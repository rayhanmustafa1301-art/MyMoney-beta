/**
 * REKAP KEUANGAN — Backend Google Apps Script (multi-pengguna)
 *
 * Penyimpanan:
 *  - Registry (daftar akun + sesi)  : 1 spreadsheet khusus, tidak pernah dikirim ke klien
 *  - Data keuangan tiap pengguna    : 1 spreadsheet TERPISAH per pengguna
 *    (sheet: Transaksi, Target, Anggaran, Pengaturan)
 *
 * Deploy: Jalankan sebagai "Saya", akses "Siapa saja" (appsscript.json sudah diatur).
 */

const SHEETS = {
  TRX:    { name: 'Transaksi',  head: ['ID', 'Tanggal', 'Jenis', 'Kategori', 'Keterangan', 'Nominal', 'Dompet', 'Tenggat', 'RefID', 'Dibuat'] },
  TARGET: { name: 'Target',     head: ['ID', 'Nama', 'Target', 'Terkumpul', 'Tenggat', 'Ikon', 'Dibuat'] },
  BUDGET: { name: 'Anggaran',   head: ['Kategori', 'Batas'] },
  SET:    { name: 'Pengaturan', head: ['Kunci', 'Nilai'] }
};
const REG = {
  USERS: { name: 'Pengguna', head: ['ID', 'Username', 'Email', 'GoogleSub', 'Nama', 'Salt', 'Hash', 'SsId', 'Dibuat', 'TerakhirMasuk', 'Admin'] },
  SESS:  { name: 'Sesi',     head: ['TokenHash', 'UserID', 'Berakhir', 'Dibuat'] }
};
const CFG = { ITER: 1000, DAYS_REMEMBER: 30, HOURS_SHORT: 24, MAX_FAIL: 6, LOCK_SEC: 600 };
let CTX_SS_ = null; // spreadsheet milik pengguna yang sedang dilayani (per eksekusi)

/* ============ WEB APP ============ */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const cfg = { google: googleEnabled_(), googleUrl: '', session: null, notice: '' };
  if (p.error) cfg.notice = 'Login Google dibatalkan.';
  else if (p.code && p.state) {
    try { cfg.session = googleFinish_(p.code, p.state); }
    catch (err) { cfg.notice = 'Login Google gagal: ' + (err && err.message ? err.message : err); }
  }
  if (cfg.google && !cfg.session) { try { cfg.googleUrl = googleAuthUrl_(); } catch (err) { cfg.google = false; } }
  const t = HtmlService.createTemplateFromFile('Index');
  t.cfg = encodeURIComponent(JSON.stringify(cfg)).replace(/'/g, '%27');
  return t.evaluate()
    .setTitle('Rekap Keuangan')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ============ UTIL ============ */
function tz_() { return Session.getScriptTimeZone() || 'Asia/Jakarta'; }
function props_() { return PropertiesService.getScriptProperties(); }

function ss_() {
  if (!CTX_SS_) throw new Error('SESI_HABIS');
  return CTX_SS_;
}
function sheet_(def) {
  const ss = ss_();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head])
      .setFontWeight('bold').setBackground('#0b3d5c').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function rows_(def) {
  const sh = sheet_(def);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, def.head.length).getValues();
}
function fmt_(v) {
  return v instanceof Date ? Utilities.formatDate(v, tz_(), "yyyy-MM-dd'T'HH:mm:ss") : (v || '');
}
/** "2026-12-05T21:45:00" atau "2026-12-05" -> Date (zona waktu skrip) */
function parseDate_(s) {
  if (!s) return '';
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2}))?)?/);
  if (!m) return new Date(s);
  return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function deleteWhere_(def, test) {
  const sh = sheet_(def);
  const data = rows_(def);
  for (let i = data.length - 1; i >= 0; i--) {
    if (test(data[i])) sh.deleteRow(i + 2);
  }
}

/* ============ REGISTRY (akun & sesi) ============ */
function regSs_() {
  const props = props_();
  const id = props.getProperty('REG_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('Rekap Keuangan — Registry (RAHASIA, jangan dibagikan)');
  props.setProperty('REG_ID', ss.getId());
  Object.keys(REG).forEach(k => regSheet_(REG[k], ss));
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  return ss;
}
function regSheet_(def, ssOpt) {
  const ss = ssOpt || regSs_();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.head.length).setValues([def.head])
      .setFontWeight('bold').setBackground('#3b0a0a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}
function userFromRow_(r, rowNo) {
  return { row: rowNo, id: String(r[0]), username: String(r[1] || ''), email: String(r[2] || ''), sub: String(r[3] || ''),
           nama: String(r[4] || ''), salt: String(r[5] || ''), hash: String(r[6] || ''), ssId: String(r[7] || ''), admin: String(r[10] || '') === 'Y' };
}
function allUsers_() {
  const sh = regSheet_(REG.USERS), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, REG.USERS.head.length).getValues().map((r, i) => userFromRow_(r, i + 2)).filter(u => u.id);
}
function findUser_(test) { const l = allUsers_(); for (let i = 0; i < l.length; i++) if (test(l[i])) return l[i]; return null; }
function publicUser_(u) {
  return { id: u.id, username: u.username, email: u.email, nama: u.nama, provider: u.sub ? 'google' : 'password', admin: u.admin };
}

function sha256hex_(s) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)); }
function hex_(bytes) { return bytes.map(b => ((b & 0xff) + 0x100).toString(16).slice(1)).join(''); }
function rand_() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); }
function pepper_() {
  const props = props_(); let p = props.getProperty('PEPPER');
  if (!p) { p = rand_() + rand_(); props.setProperty('PEPPER', p); }
  return p;
}
function hashPw_(pw, salt, iter) {
  const sb = Utilities.newBlob(salt).getBytes();
  let h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pepper_() + pw, Utilities.Charset.UTF_8);
  for (let i = 0; i < iter; i++) h = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h.concat(sb));
  return iter + '$' + hex_(h);
}
function checkPw_(pw, u) {
  if (!u.hash || u.hash.indexOf('$') < 0) return false;
  const iter = parseInt(u.hash.split('$')[0], 10) || CFG.ITER;
  return hashPw_(pw, u.salt, iter) === u.hash;
}

/** Buat spreadsheet data khusus pengguna */
function createUserSs_(label) {
  const ss = SpreadsheetApp.create('Rekap Keuangan — ' + label);
  const prev = CTX_SS_; CTX_SS_ = ss;
  try { Object.keys(SHEETS).forEach(k => sheet_(SHEETS[k])); } finally { CTX_SS_ = prev; }
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  return ss.getId();
}
function addUser_(f) {
  const id = 'u' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
  const ssId = createUserSs_(f.username || f.email || id);
  const now = new Date();
  regSheet_(REG.USERS).appendRow([id, f.username || '', f.email || '', f.sub || '', f.nama || '', f.salt || '', f.hash || '', ssId, now, now, '']);
  return findUser_(u => u.id === id);
}

/* ---- sesi ---- */
function newSession_(user, remember) {
  const token = rand_();
  const h = sha256hex_(token);
  const now = Date.now();
  const exp = now + (remember ? CFG.DAYS_REMEMBER * 864e5 : CFG.HOURS_SHORT * 36e5);
  const sh = regSheet_(REG.SESS);
  sh.appendRow([h, user.id, exp, new Date(now)]);
  CacheService.getScriptCache().put('S_' + h, JSON.stringify({ uid: user.id, exp: exp }), Math.min(21600, Math.floor((exp - now) / 1000)));
  if (sh.getLastRow() > 300) purgeSessions_();
  return { token: token, expires: exp, remember: !!remember };
}
function purgeSessions_() {
  const sh = regSheet_(REG.SESS), last = sh.getLastRow();
  if (last < 2) return;
  const data = sh.getRange(2, 1, last - 1, 4).getValues(), now = Date.now();
  for (let i = data.length - 1; i >= 0; i--) if (Number(data[i][2]) < now) sh.deleteRow(i + 2);
}
function payload_(user, sess) {
  return { token: sess.token, expires: sess.expires, remember: sess.remember, user: publicUser_(user) };
}
function userById_(uid) { return findUser_(u => u.id === uid); }

/** Validasi token → set CTX_SS_ ke spreadsheet milik pengguna. Melempar SESI_HABIS bila tidak valid. */
function auth_(token) {
  if (!token) throw new Error('SESI_HABIS');
  const cache = CacheService.getScriptCache();
  const h = sha256hex_(String(token));
  let s = null;
  const c = cache.get('S_' + h);
  if (c) { try { s = JSON.parse(c); } catch (e) {} }
  if (!s) {
    const sh = regSheet_(REG.SESS);
    const f = sh.getLastRow() > 1 ? sh.createTextFinder(h).matchEntireCell(true).findNext() : null;
    if (!f) throw new Error('SESI_HABIS');
    const r = sh.getRange(f.getRow(), 1, 1, 4).getValues()[0];
    s = { uid: String(r[1]), exp: Number(r[2]) };
    if (s.exp > Date.now()) cache.put('S_' + h, JSON.stringify(s), Math.min(21600, Math.floor((s.exp - Date.now()) / 1000)));
  }
  if (!s.exp || s.exp < Date.now()) throw new Error('SESI_HABIS');
  let ssId = cache.get('U_' + s.uid);
  if (!ssId) {
    const u = userById_(s.uid);
    if (!u || !u.ssId) throw new Error('SESI_HABIS');
    ssId = u.ssId; cache.put('U_' + s.uid, ssId, 21600);
  }
  try { CTX_SS_ = SpreadsheetApp.openById(ssId); } catch (e) { throw new Error('Data pengguna tidak dapat dibuka.'); }
  return s.uid;
}

/* ============ AUTH: USERNAME & PASSWORD ============ */
function cleanUsername_(u) { return String(u || '').trim().toLowerCase(); }

function authRegister(username, password, nama, remember) {
  username = cleanUsername_(username); password = String(password || ''); nama = String(nama || '').trim().slice(0, 24);
  if (!/^[a-z0-9_.]{3,24}$/.test(username)) throw new Error('Username 3–24 karakter: huruf kecil, angka, titik, atau garis bawah.');
  if (password.length < 6) throw new Error('Password minimal 6 karakter.');
  if (password.length > 100) throw new Error('Password terlalu panjang.');
  return withLock_(() => {
    if (findUser_(u => u.username === username)) throw new Error('Username sudah dipakai, coba yang lain.');
    const salt = rand_().slice(0, 32);
    const user = addUser_({ username: username, nama: nama || username, salt: salt, hash: hashPw_(password, salt, CFG.ITER) });
    return payload_(user, newSession_(user, !!remember));
  });
}

function authLogin(username, password, remember) {
  username = cleanUsername_(username); password = String(password || '');
  if (!username || !password) throw new Error('Isi username dan password.');
  const cache = CacheService.getScriptCache(), fk = 'F_' + username;
  const fails = parseInt(cache.get(fk) || '0', 10);
  if (fails >= CFG.MAX_FAIL) throw new Error('Terlalu banyak percobaan gagal. Coba lagi dalam 10 menit.');
  const user = findUser_(u => u.username === username && !u.sub);
  if (!user || !checkPw_(password, user)) {
    cache.put(fk, String(fails + 1), CFG.LOCK_SEC);
    throw new Error('Username atau password salah.');
  }
  cache.remove(fk);
  const sess = newSession_(user, !!remember);
  regSheet_(REG.USERS).getRange(user.row, 10).setValue(new Date());
  return payload_(user, sess);
}

/** Cek token tersimpan → data pengguna, atau null bila tidak valid */
function authSession(token) {
  try {
    const uid = auth_(token); const u = userById_(uid);
    if (!u) return null;
    return { token: token, expires: null, user: publicUser_(u) };
  } catch (e) { return null; }
}

function authLogout(token) {
  try {
    const h = sha256hex_(String(token || ''));
    CacheService.getScriptCache().remove('S_' + h);
    const sh = regSheet_(REG.SESS);
    const f = sh.getLastRow() > 1 ? sh.createTextFinder(h).matchEntireCell(true).findNext() : null;
    if (f) sh.deleteRow(f.getRow());
  } catch (e) {}
  return true;
}

function authChangePassword(token, oldPw, newPw) {
  const uid = auth_(token); newPw = String(newPw || '');
  if (newPw.length < 6) throw new Error('Password baru minimal 6 karakter.');
  return withLock_(() => {
    const u = userById_(uid);
    if (!u || u.sub) throw new Error('Akun Google tidak memakai password.');
    if (!checkPw_(String(oldPw || ''), u)) throw new Error('Password lama salah.');
    const salt = rand_().slice(0, 32);
    const sh = regSheet_(REG.USERS);
    sh.getRange(u.row, 6, 1, 2).setValues([[salt, hashPw_(newPw, salt, CFG.ITER)]]);
    return true;
  });
}

/* ============ AUTH: GOOGLE (OAuth code flow) ============ */
function googleEnabled_() { const p = props_(); return !!(p.getProperty('GOOGLE_CLIENT_ID') && p.getProperty('GOOGLE_CLIENT_SECRET')); }
function redirectUri_() { return ScriptApp.getService().getUrl(); }
function googleAuthUrl_() {
  const nonce = rand_().slice(0, 40);
  CacheService.getScriptCache().put('G_' + nonce, '1', 600);
  const q = {
    client_id: props_().getProperty('GOOGLE_CLIENT_ID'), redirect_uri: redirectUri_(), response_type: 'code',
    scope: 'openid email profile', prompt: 'select_account'
  };
  return 'https://accounts.google.com/o/oauth2/v2/auth?' +
    Object.keys(q).map(k => k + '=' + encodeURIComponent(q[k])).join('&') + '&state=' + nonce; // state harus paling akhir
}
function googleFinish_(code, state) {
  const parts = String(state).split('~'), nonce = parts[0], remember = parts[1] === '1';
  const cache = CacheService.getScriptCache();
  if (!cache.get('G_' + nonce)) throw new Error('permintaan kedaluwarsa, ulangi.');
  cache.remove('G_' + nonce);
  const p = props_();
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', {
    method: 'post', muteHttpExceptions: true,
    payload: { code: code, client_id: p.getProperty('GOOGLE_CLIENT_ID'), client_secret: p.getProperty('GOOGLE_CLIENT_SECRET'),
               redirect_uri: redirectUri_(), grant_type: 'authorization_code' }
  });
  const j = JSON.parse(res.getContentText() || '{}');
  if (!j.id_token) throw new Error(j.error_description || j.error || 'token tidak diterima.');
  let b = j.id_token.split('.')[1].replace(/-/g, '+').replace(/_/g, '/'); while (b.length % 4) b += '=';
  const info = JSON.parse(Utilities.newBlob(Utilities.base64Decode(b)).getDataAsString());
  if (info.aud !== p.getProperty('GOOGLE_CLIENT_ID')) throw new Error('token tidak cocok.');
  if (!info.email_verified) throw new Error('email Google belum terverifikasi.');
  return withLock_(() => {
    let user = findUser_(u => u.sub === info.sub);
    if (!user) user = addUser_({ sub: info.sub, email: String(info.email || '').toLowerCase(), nama: String(info.given_name || info.name || '').slice(0, 24) });
    regSheet_(REG.USERS).getRange(user.row, 10).setValue(new Date());
    return payload_(user, newSession_(user, remember));
  });
}

/* ============ READ ============ */
function getAllData(token) {
  const uid = auth_(token);
  const trx = rows_(SHEETS.TRX).filter(r => r[0]).map(r => ({
    id: String(r[0]), tanggal: fmt_(r[1]), jenis: String(r[2]), kategori: String(r[3] || 'Lainnya'),
    ket: String(r[4] || ''), nominal: Number(r[5]) || 0, dompet: String(r[6] || 'Tunai'),
    tenggat: fmt_(r[7]), ref: String(r[8] || '')
  }));
  const targets = rows_(SHEETS.TARGET).filter(r => r[0]).map(r => ({
    id: String(r[0]), nama: String(r[1]), target: Number(r[2]) || 0, terkumpul: Number(r[3]) || 0,
    tenggat: fmt_(r[4]), ikon: String(r[5] || '🎯')
  }));
  const budgets = rows_(SHEETS.BUDGET).filter(r => r[0]).map(r => ({ kategori: String(r[0]), batas: Number(r[1]) || 0 }));
  const settings = {};
  rows_(SHEETS.SET).forEach(r => { if (r[0]) settings[r[0]] = String(r[1]); });
  const u = userById_(uid);
  if (u && u.admin) settings.__ssUrl = ss_().getUrl(); // hanya admin yang boleh membuka spreadsheet
  return { trx, targets, budgets, settings };
}

/* ============ TRANSAKSI ============ */
function addTransactions(token, list) {
  auth_(token);
  if (!list || !list.length) return [];
  return withLock_(() => {
    const sh = sheet_(SHEETS.TRX);
    const now = new Date();
    const vals = list.map(t => [
      t.id || Utilities.getUuid(),
      t.tanggal ? parseDate_(t.tanggal) : now,
      t.jenis,
      t.kategori || 'Lainnya',
      t.ket || '',
      Math.abs(Number(t.nominal)) || 0,
      t.dompet || 'Tunai',
      t.tenggat ? parseDate_(t.tenggat) : '',
      t.ref || '',
      now
    ]);
    const start = sh.getLastRow() + 1;
    sh.getRange(start, 1, vals.length, vals[0].length).setValues(vals);
    sh.getRange(start, 2, vals.length, 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(start, 6, vals.length, 1).setNumberFormat('"Rp" #,##0');
    sh.getRange(start, 8, vals.length, 1).setNumberFormat('dd/MM/yyyy');
    return vals.map(v => v[0]);
  });
}

/** Hapus transaksi; jika yang dihapus hutang, pelunasannya ikut terhapus */
function deleteTransactions(token, ids) {
  auth_(token);
  const set = {};
  (ids || []).forEach(id => set[id] = true);
  return withLock_(() => {
    deleteWhere_(SHEETS.TRX, r => set[String(r[0])] || (String(r[2]) === 'pelunasan' && set[String(r[8])]));
    return true;
  });
}

/* ============ TARGET TABUNGAN ============ */
function saveTarget(token, t) {
  auth_(token);
  return withLock_(() => {
    const sh = sheet_(SHEETS.TARGET);
    const data = rows_(SHEETS.TARGET);
    const row = [t.id, t.nama, Number(t.target) || 0, Number(t.terkumpul) || 0,
                 t.tenggat ? parseDate_(t.tenggat) : '', t.ikon || '🎯', new Date()];
    const idx = data.findIndex(r => String(r[0]) === t.id);
    if (idx >= 0) { row[6] = data[idx][6]; sh.getRange(idx + 2, 1, 1, row.length).setValues([row]); }
    else sh.appendRow(row);
    return true;
  });
}
function addToTarget(token, id, delta) {
  auth_(token);
  return withLock_(() => {
    const sh = sheet_(SHEETS.TARGET);
    const data = rows_(SHEETS.TARGET);
    const idx = data.findIndex(r => String(r[0]) === id);
    if (idx < 0) throw new Error('Target tidak ditemukan');
    const val = Math.max(0, (Number(data[idx][3]) || 0) + Number(delta));
    sh.getRange(idx + 2, 4).setValue(val);
    return val;
  });
}
function deleteTarget(token, id) {
  auth_(token);
  return withLock_(() => { deleteWhere_(SHEETS.TARGET, r => String(r[0]) === id); return true; });
}

/* ============ ANGGARAN ============ */
function setBudgets(token, list) {
  auth_(token);
  return withLock_(() => {
    const sh = sheet_(SHEETS.BUDGET);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
    const vals = (list || []).filter(b => b.kategori && Number(b.batas) > 0).map(b => [b.kategori, Number(b.batas)]);
    if (vals.length) sh.getRange(2, 1, vals.length, 2).setValues(vals);
    return true;
  });
}

/* ============ PENGATURAN ============ */
function setSetting(token, key, value) {
  auth_(token);
  if (String(key).indexOf('__') === 0) throw new Error('Kunci tidak valid');
  return withLock_(() => {
    const sh = sheet_(SHEETS.SET);
    const data = rows_(SHEETS.SET);
    const idx = data.findIndex(r => r[0] === key);
    if (idx >= 0) sh.getRange(idx + 2, 2).setValue(value);
    else sh.appendRow([key, value]);
    return true;
  });
}

/* ============ SETUP & ADMIN (jalankan dari editor) ============ */

/** Jalankan sekali: membuat registry dan menampilkan langkah selanjutnya */
function setup() {
  const reg = regSs_();
  Logger.log('Registry siap (RAHASIA, jangan dibagikan): ' + reg.getUrl());
  Logger.log('Login Google: ' + (googleEnabled_() ? 'AKTIF' : 'belum diatur (opsional, lihat petunjuk)'));
  Logger.log('Redirect URI untuk Google Cloud Console: ' + redirectUri_());
}

/** Opsional: isi GOOGLE_CLIENT_ID & GOOGLE_CLIENT_SECRET lewat sini (atau lewat Project Settings → Script Properties) */
function setGoogleClient(clientId, clientSecret) {
  props_().setProperties({ GOOGLE_CLIENT_ID: clientId, GOOGLE_CLIENT_SECRET: clientSecret });
  Logger.log('Tersimpan. Login Google aktif.');
}

/**
 * Pindahkan data lama (spreadsheet sebelum ada login) ke sebuah akun.
 * Langkah: daftar dulu di aplikasi, lalu jalankan hubungkanDataLama('usernameKamu') dari editor.
 * Akun tersebut juga menjadi admin (boleh membuka tautan spreadsheet).
 */
function hubungkanDataLama(username) {
  username = cleanUsername_(username);
  const user = findUser_(u => u.username === username);
  if (!user) throw new Error('Akun "' + username + '" belum terdaftar. Daftar dulu di aplikasi.');
  let id = props_().getProperty('SS_ID');
  if (!id) { try { const a = SpreadsheetApp.getActiveSpreadsheet(); if (a) id = a.getId(); } catch (e) {} }
  if (!id) throw new Error('Spreadsheet lama tidak ditemukan (SS_ID kosong).');
  const sh = regSheet_(REG.USERS);
  sh.getRange(user.row, 8).setValue(id);
  sh.getRange(user.row, 11).setValue('Y');
  CacheService.getScriptCache().remove('U_' + user.id);
  Logger.log('Data lama kini terhubung ke akun ' + username + '.');
}

/** Atur ulang password pengguna yang lupa (tidak ada fitur email) */
function resetPassword(username, passwordBaru) {
  username = cleanUsername_(username);
  const user = findUser_(u => u.username === username && !u.sub);
  if (!user) throw new Error('Akun tidak ditemukan.');
  if (String(passwordBaru || '').length < 6) throw new Error('Password minimal 6 karakter.');
  const salt = rand_().slice(0, 32);
  regSheet_(REG.USERS).getRange(user.row, 6, 1, 2).setValues([[salt, hashPw_(String(passwordBaru), salt, CFG.ITER)]]);
  Logger.log('Password ' + username + ' diperbarui.');
}