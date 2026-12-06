/**
 * REKAP KEUANGAN — Modul SOSIAL (file tambahan, Code.gs TIDAK diubah)
 *
 * Fitur: cari username, pertemanan, profil publik, chat antar pengguna.
 * Memakai fungsi/konstanta dari Code.gs: REG, SHEETS, SHEET helper (regSheet_, rows_, fmt_, allUsers_,
 * userById_, findUser_, withLock_, sha256hex_, rand_, tz_, cleanUsername_, CTX_SS_).
 *
 * Sheet baru di Registry (dibuat otomatis saat pertama dipakai):
 *   - Teman : relasi pertemanan + penghitung pesan belum dibaca
 *   - Pesan : isi chat
 */

const SOC = {
  FR:  { name: 'Teman', head: ['ID', 'UserA', 'UserB', 'Status', 'Dibuat', 'BelumA', 'BelumB', 'Terakhir', 'WaktuTerakhir'] },
  MSG: { name: 'Pesan', head: ['ID', 'Kunci', 'Dari', 'Ke', 'Teks', 'Waktu'] }
};
const SOC_CFG = {
  CARD_TTL: 120,          // detik: cache kartu profil singkat (nama/foto/bingkai)
  MAX_TEXT: 500,          // panjang maksimal 1 pesan
  MSG_PER_MIN: 20,        // batas kirim pesan per menit
  SEARCH_PER_MIN: 30,     // batas pencarian per menit
  MAX_PENDING: 30,        // maksimal permintaan pertemanan tertunda
  HISTORY: 80,            // jumlah pesan terakhir yang dimuat
  TRX_SHOWN: 30,          // jumlah transaksi terbaru yang tampil di profil teman
  SHARE_SALDO_DEFAULT: true, // default: teman boleh lihat saldo (bisa dimatikan tiap pengguna)
  SHARE_TRX_DEFAULT: true    // default: teman boleh lihat riwayat transaksi (bisa dimatikan tiap pengguna)
};
const SOC_MISI = [
  ['m1', 'count', 1], ['m2', 'income', 1e6], ['m3', 'count', 50], ['m4', 'best', 7], ['m5', 'tabungan', 1e6],
  ['m6', 'free', 1], ['m7', 'surplus', 3], ['m8', 'income', 1e7], ['m9', 'best', 30], ['m10', 'income', 1e8]
];
const SOC_DEV = 'dev_ray'; // akun Developer: semua misi/bingkai terbuka + bingkai eksklusif 'dev'
const SOC_TITLES = [[1, 'Pemula'], [3, 'Penabung'], [6, 'Perencana'], [10, 'Ahli Finansial'], [15, 'Master'], [25, 'Sultan']];

/* ============ UTIL INTERNAL ============ */

/** Validasi token TANPA membuka spreadsheet pengguna (cepat, untuk fitur sosial) */
function socUid_(token) {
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
  return s.uid;
}
function socVer_(uid) {
  const c = CacheService.getScriptCache();
  let v = c.get('FV_' + uid);
  if (!v) { v = String(Date.now()); c.put('FV_' + uid, v, 21600); }
  return v;
}
function socBump_(ids) {
  const o = {}, n = Date.now() + '.' + Math.floor(Math.random() * 1e6);
  ids.forEach(id => o['FV_' + id] = n);
  CacheService.getScriptCache().putAll(o, 21600);
}
function socLimit_(uid, tag, max) {
  const c = CacheService.getScriptCache(), k = 'L_' + tag + '_' + uid;
  const n = parseInt(c.get(k) || '0', 10);
  if (n >= max) throw new Error('Terlalu cepat, coba lagi sebentar.');
  c.put(k, String(n + 1), 60);
}
function socKey_(a, b) { return a < b ? a + '|' + b : b + '|' + a; }

function socRows_() {
  const sh = regSheet_(SOC.FR), last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 9).getValues().map((r, i) => ({
    row: i + 2, id: String(r[0]), a: String(r[1]), b: String(r[2]), status: String(r[3]),
    since: r[4] instanceof Date ? r[4].getTime() : Number(r[4]) || 0,
    unA: Number(r[5]) || 0, unB: Number(r[6]) || 0, last: String(r[7] || ''), lastT: Number(r[8]) || 0
  })).filter(x => x.id);
}
function socFind_(rows, x, y) {
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    if ((r.a === x && r.b === y) || (r.a === y && r.b === x)) return r;
  }
  return null;
}
function socUn_(fr, uid) { return fr.a === uid ? fr.unA : fr.unB; }
function socRel_(rows, me, other) {
  const f = socFind_(rows, me, other);
  if (!f) return 'none';
  if (f.status === 'accepted') return 'friend';
  return f.a === me ? 'sent' : 'received';
}
function socNeedFriend_(uid, other) {
  const f = socFind_(socRows_(), uid, other);
  if (!f || f.status !== 'accepted') throw new Error('Kalian belum berteman.');
  return f;
}

/** Jalankan fn dengan spreadsheet milik pengguna lain (read-only dalam praktik) */
function withUserSs_(ssId, fn) {
  const prev = CTX_SS_;
  CTX_SS_ = SpreadsheetApp.openById(ssId);
  try { return fn(); } finally { CTX_SS_ = prev; }
}

/** Baca data keuangan seorang pengguna dalam bentuk sama seperti getAllData */
function socLoad_(ssId) {
  const empty = { trx: [], targets: [], settings: {} };
  if (!ssId) return empty;
  try {
    return withUserSs_(ssId, () => {
      const trx = rows_(SHEETS.TRX).filter(r => r[0]).map(r => ({
        id: String(r[0]), tanggal: fmt_(r[1]), jenis: String(r[2]), kategori: String(r[3] || 'Lainnya'),
        ket: String(r[4] || ''), nominal: Number(r[5]) || 0, dompet: String(r[6] || 'Tunai'), ref: String(r[8] || '')
      }));
      const targets = rows_(SHEETS.TARGET).filter(r => r[0]).map(r => ({
        nama: String(r[1]), target: Number(r[2]) || 0, terkumpul: Number(r[3]) || 0, ikon: String(r[5] || '🎯')
      }));
      const settings = {};
      rows_(SHEETS.SET).forEach(r => { if (r[0]) settings[r[0]] = String(r[1]); });
      return { trx: trx, targets: targets, settings: settings };
    });
  } catch (e) { return empty; }
}
function socSettings_(ssId) {
  try {
    return withUserSs_(ssId, () => {
      const s = {};
      rows_(SHEETS.SET).forEach(r => { if (r[0]) s[r[0]] = String(r[1]); });
      return s;
    });
  } catch (e) { return {}; }
}

/** Bingkai 'dev' hanya sah untuk akun Developer */
function socFrame_(u, b) {
  b = String(b || 'none');
  return b === 'dev' && u.username !== SOC_DEV ? 'none' : b;
}

/* ---- kartu profil singkat (nama, foto, bingkai) ---- */
function socBuildCard_(u) {
  const s = socSettings_(u.ssId);
  const c = {
    id: u.id, username: u.username || '', nama: String(s.nama || u.nama || u.username || 'Pengguna').slice(0, 24),
    avatar: String(s.avatar || ''), bingkai: socFrame_(u, s.bingkai)
  };
  c.rev = sha256hex_(c.nama + '|' + c.bingkai + '|' + c.avatar + '|' + c.username).slice(0, 10);
  return c;
}
/** known = { id: rev } milik klien; foto tidak dikirim ulang bila rev sama */
function socCards_(users, known) {
  known = known || {};
  const cache = CacheService.getScriptCache();
  const got = users.length ? cache.getAll(users.map(u => 'PC_' + u.id)) : {};
  const out = {};
  users.forEach(u => {
    let c = null;
    const raw = got['PC_' + u.id];
    if (raw) { try { c = JSON.parse(raw); } catch (e) {} }
    if (!c) {
      c = socBuildCard_(u);
      try { cache.put('PC_' + u.id, JSON.stringify(c), SOC_CFG.CARD_TTL); } catch (e) {}
    }
    const o = { id: c.id, username: c.username, nama: c.nama, bingkai: c.bingkai, rev: c.rev };
    if (known[c.id] === c.rev) o.same = true; else o.avatar = c.avatar;
    out[u.id] = o;
  });
  return out;
}

/* ---- statistik, misi, level ---- */
function socStats_(d) {
  let income = 0;
  const days = {}, months = {}, debts = {}, paid = {};
  d.trx.forEach(t => {
    const day = String(t.tanggal).slice(0, 10);
    days[day] = 1;
    const mk = day.slice(0, 7);
    const m = months[mk] || (months[mk] = { i: 0, o: 0 });
    if (t.jenis === 'pemasukan') { income += t.nominal; m.i += t.nominal; }
    else if (t.jenis === 'pengeluaran' || t.jenis === 'beban') m.o += t.nominal;
    else if (t.jenis === 'hutang') debts[t.id] = t.nominal;
    else if (t.jenis === 'pelunasan') paid[t.ref] = (paid[t.ref] || 0) + t.nominal;
  });
  const keys = Object.keys(days).sort();
  let best = 0, run = 0, prev = null;
  keys.forEach(k => {
    const p = k.split('-'), ms = Date.UTC(+p[0], +p[1] - 1, +p[2]);
    run = prev !== null && ms - prev === 864e5 ? run + 1 : 1;
    if (run > best) best = run;
    prev = ms;
  });
  let surplus = 0, sr = 0;
  if (keys.length) {
    let y = +keys[0].slice(0, 4), mo = +keys[0].slice(5, 7) - 1;
    const n = new Date(), ny = n.getFullYear(), nm = n.getMonth();
    while (y < ny || (y === ny && mo <= nm)) {
      const k = y + '-' + (mo + 1 < 10 ? '0' : '') + (mo + 1);
      const m = months[k] || { i: 0, o: 0 };
      sr = m.i > 0 && m.i > m.o ? sr + 1 : 0;
      if (sr > surplus) surplus = sr;
      if (++mo > 11) { mo = 0; y++; }
    }
  }
  const dk = Object.keys(debts);
  return {
    income: income, count: d.trx.length, best: best, surplus: surplus, since: keys[0] || '',
    tabungan: d.targets.reduce((a, t) => a + t.terkumpul, 0),
    debtsAll: dk.length, debtOpen: dk.filter(k => (paid[k] || 0) < debts[k]).length
  };
}
function socDone_(st, settings) {
  const valid = {}; SOC_MISI.forEach(m => valid[m[0]] = 1);
  const set = {};
  String(settings.misiSelesai || '').split(',').forEach(x => { if (valid[x]) set[x] = 1; });
  SOC_MISI.forEach(m => {
    const v = m[1] === 'free' ? (st.debtsAll > 0 && st.debtOpen === 0 ? 1 : 0) : st[m[1]];
    if (v >= m[2]) set[m[0]] = 1;
  });
  return Object.keys(set);
}
function socLevel_(st, doneCount) {
  const xp = st.count * 10 + st.best * 20 + doneCount * 150 + Math.min(500, Math.floor(st.income / 100000));
  const lv = Math.floor(Math.sqrt(xp / 40)) + 1;
  let title = SOC_TITLES[0][1];
  SOC_TITLES.forEach(t => { if (lv >= t[0]) title = t[1]; });
  return { lv: lv, title: title, xp: xp, cur: 40 * (lv - 1) * (lv - 1), next: 40 * lv * lv };
}

/* ============ PENCARIAN & PERTEMANAN ============ */

/** Cari pengguna berdasarkan username. Hasil: { cards, list:[id,...] } */
function socialSearch(token, q, known) {
  const uid = socUid_(token);
  socLimit_(uid, 'search', SOC_CFG.SEARCH_PER_MIN);
  q = String(q || '').toLowerCase().replace(/[^a-z0-9_.]/g, '');
  if (q.length < 2) return { cards: {}, list: [] };
  const hits = allUsers_().filter(u => u.username && u.id !== uid && u.username.indexOf(q) >= 0);
  hits.sort((a, b) => {
    const ra = a.username === q ? 0 : a.username.indexOf(q) === 0 ? 1 : 2;
    const rb = b.username === q ? 0 : b.username.indexOf(q) === 0 ? 1 : 2;
    return ra - rb || (a.username < b.username ? -1 : 1);
  });
  const top = hits.slice(0, 12);
  return { cards: socCards_(top, known), list: top.map(u => u.id) };
}

/** Daftar teman, permintaan masuk & keluar */
function socialFriends(token, known) {
  const uid = socUid_(token);
  const rows = socRows_().filter(r => r.a === uid || r.b === uid);
  const byId = {};
  allUsers_().forEach(u => byId[u.id] = u);
  const friends = [], incoming = [], outgoing = [], need = [];
  rows.forEach(r => {
    const other = r.a === uid ? r.b : r.a, ou = byId[other];
    if (!ou) return;
    need.push(ou);
    if (r.status === 'accepted') friends.push({ id: other, unread: socUn_(r, uid), last: r.last, lastT: r.lastT, since: r.since });
    else if (r.b === uid) incoming.push(other);
    else outgoing.push(other);
  });
  friends.sort((x, y) => (y.lastT || y.since) - (x.lastT || x.since));
  return { v: socVer_(uid), cards: socCards_(need, known), friends: friends, incoming: incoming, outgoing: outgoing };
}

/** Kirim permintaan pertemanan (otomatis diterima bila pihak lain sudah meminta lebih dulu) */
function socialRequest(token, userId) {
  const uid = socUid_(token);
  userId = String(userId || '');
  if (!userId || userId === uid) throw new Error('Pengguna tidak valid.');
  if (!userById_(userId)) throw new Error('Pengguna tidak ditemukan.');
  return withLock_(() => {
    const rows = socRows_(), ex = socFind_(rows, uid, userId), sh = regSheet_(SOC.FR);
    if (ex) {
      if (ex.status === 'accepted') throw new Error('Kalian sudah berteman.');
      if (ex.a === uid) throw new Error('Permintaan sudah dikirim.');
      sh.getRange(ex.row, 4).setValue('accepted');
      socBump_([uid, userId]);
      return 'friend';
    }
    if (rows.filter(r => r.a === uid && r.status === 'pending').length >= SOC_CFG.MAX_PENDING)
      throw new Error('Terlalu banyak permintaan yang belum dijawab.');
    sh.appendRow(['f' + Utilities.getUuid().replace(/-/g, '').slice(0, 12), uid, userId, 'pending', Date.now(), 0, 0, '', 0]);
    socBump_([uid, userId]);
    return 'sent';
  });
}

/** Terima / tolak permintaan masuk */
function socialRespond(token, fromId, accept) {
  const uid = socUid_(token);
  fromId = String(fromId || '');
  return withLock_(() => {
    const f = socRows_().filter(r => r.a === fromId && r.b === uid && r.status === 'pending')[0];
    if (!f) throw new Error('Permintaan tidak ditemukan.');
    const sh = regSheet_(SOC.FR);
    if (accept) sh.getRange(f.row, 4).setValue('accepted'); else sh.deleteRow(f.row);
    socBump_([uid, fromId]);
    return !!accept;
  });
}

/** Batalkan permintaan terkirim atau hapus teman (riwayat chat ikut dihapus) */
function socialRemove(token, otherId) {
  const uid = socUid_(token);
  otherId = String(otherId || '');
  return withLock_(() => {
    const f = socFind_(socRows_(), uid, otherId);
    if (!f) return true;
    regSheet_(SOC.FR).deleteRow(f.row);
    socPurgeMsgs_(socKey_(uid, otherId));
    socBump_([uid, otherId]);
    return true;
  });
}
function socPurgeMsgs_(key) {
  const sh = regSheet_(SOC.MSG);
  if (sh.getLastRow() < 2) return;
  const found = sh.createTextFinder(key).matchEntireCell(true).findAll();
  const rows = found.map(r => r.getRow()).filter(r => r > 1).sort((a, b) => b - a);
  rows.forEach(r => sh.deleteRow(r));
}

/** Untuk akun Google yang belum punya username agar bisa ditemukan teman */
function socialSetUsername(token, username) {
  const uid = socUid_(token);
  username = cleanUsername_(username);
  if (!/^[a-z0-9_.]{3,24}$/.test(username)) throw new Error('Username 3–24 karakter: huruf kecil, angka, titik, atau garis bawah.');
  return withLock_(() => {
    const u = userById_(uid);
    if (!u) throw new Error('SESI_HABIS');
    if (u.username) throw new Error('Username sudah ditetapkan.');
    if (findUser_(x => x.username === username)) throw new Error('Username sudah dipakai, coba yang lain.');
    regSheet_(REG.USERS).getRange(u.row, 2).setValue(username);
    CacheService.getScriptCache().remove('PC_' + uid);
    return username;
  });
}

/* ============ POLLING RINGAN ============ */

function socSummary_(uid) {
  let unread = 0, req = 0;
  socRows_().forEach(r => {
    if (r.a !== uid && r.b !== uid) return;
    if (r.status === 'accepted') unread += socUn_(r, uid);
    else if (r.b === uid) req++;
  });
  return { unread: unread, req: req };
}
/** Murah: hanya membandingkan versi di cache. Data baru dihitung bila ada perubahan. */
function socialPoll(token, ver) {
  const uid = socUid_(token), v = socVer_(uid);
  if (String(ver || '') === v) return { v: v, same: true };
  const s = socSummary_(uid);
  return { v: v, same: false, unread: s.unread, req: s.req };
}

/* ============ PROFIL PUBLIK ============ */

const SOC_SIGN = { pemasukan: 1, hutang: 1, pengeluaran: -1, beban: -1, pelunasan: -1 };

function socialProfile(token, targetId) {
  const uid = socUid_(token);
  targetId = String(targetId || '');
  const u = userById_(targetId);
  if (!u) throw new Error('Pengguna tidak ditemukan.');
  const self = targetId === uid;
  const rel = self ? 'self' : socRel_(socRows_(), uid, targetId);
  const d = socLoad_(u.ssId), s = d.settings;
  const st = socStats_(d);
  const isDev = u.username === SOC_DEV;
  const done = isDev ? SOC_MISI.map(m => m[0]) : socDone_(st, s);
  const lv = socLevel_(st, done.length);
  if (isDev) lv.title = 'Developer';
  const out = {
    id: u.id, username: u.username || '', rel: rel,
    nama: String(s.nama || u.nama || u.username || 'Pengguna').slice(0, 24),
    avatar: String(s.avatar || ''), banner: String(s.banner || 'tema'), bingkai: socFrame_(u, s.bingkai),
    since: st.since, level: lv, done: done, stats: { count: st.count, best: st.best },
    saldo: null, trx: null, lock: null
  };
  if (!(self || rel === 'friend')) { out.lock = { all: true }; return out; }

  const flag = (k, def) => s[k] == null || s[k] === '' ? def : s[k] !== '0';
  const showSaldo = self || flag('shareSaldo', SOC_CFG.SHARE_SALDO_DEFAULT);
  const showTrx = self || flag('shareTrx', SOC_CFG.SHARE_TRX_DEFAULT);
  out.lock = { all: false, saldo: !showSaldo, trx: !showTrx };

  if (showSaldo) {
    const w = { 'Tunai': 0, 'Bank': 0, 'E-Wallet': 0 };
    let total = 0;
    const mk = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM');
    let masuk = 0, keluar = 0;
    d.trx.forEach(t => {
      const v = (SOC_SIGN[t.jenis] || 0) * t.nominal;
      total += v;
      w[t.dompet] = (w[t.dompet] || 0) + v;
      if (String(t.tanggal).slice(0, 7) === mk) {
        if (t.jenis === 'pemasukan') masuk += t.nominal;
        else if (t.jenis === 'pengeluaran' || t.jenis === 'beban') keluar += t.nominal;
      }
    });
    out.saldo = { total: total, wallets: w, tabungan: st.tabungan, bulan: { masuk: masuk, keluar: keluar }, targets: d.targets.slice(0, 12) };
  }
  if (showTrx) {
    out.trx = d.trx.slice().sort((a, b) => a.tanggal < b.tanggal ? 1 : a.tanggal > b.tanggal ? -1 : 0)
      .slice(0, SOC_CFG.TRX_SHOWN)
      .map(t => ({ id: t.id, tanggal: t.tanggal, jenis: t.jenis, kategori: t.kategori, ket: t.ket, nominal: t.nominal, dompet: t.dompet }));
  }
  return out;
}

/* ============ CHAT ============ */

function socialSend(token, toId, text) {
  const uid = socUid_(token);
  toId = String(toId || '');
  text = String(text || '').replace(/\r/g, '').trim();
  if (!text) throw new Error('Pesan kosong.');
  if (text.length > SOC_CFG.MAX_TEXT) text = text.slice(0, SOC_CFG.MAX_TEXT);
  socLimit_(uid, 'msg', SOC_CFG.MSG_PER_MIN);
  return withLock_(() => {
    const rows = socRows_(), fr = socFind_(rows, uid, toId);
    if (!fr || fr.status !== 'accepted') throw new Error('Kalian belum berteman.');
    const now = Date.now(), id = 'm' + now.toString(36) + rand_().slice(0, 4);
    const sh = regSheet_(SOC.MSG), row = sh.getLastRow() + 1;
    const rg = sh.getRange(row, 1, 1, 6);
    rg.setNumberFormats([['@', '@', '@', '@', '@', '0']]); // teks polos: "=..." tidak dianggap rumus
    rg.setValues([[id, socKey_(uid, toId), uid, toId, text, now]]);
    const fsh = regSheet_(SOC.FR);
    fsh.getRange(fr.row, 8).setNumberFormat('@');
    fsh.getRange(fr.row, fr.a === uid ? 7 : 6).setValue((fr.a === uid ? fr.unB : fr.unA) + 1);
    fsh.getRange(fr.row, 8, 1, 2).setValues([[text.replace(/\s+/g, ' ').slice(0, 60), now]]);
    socBump_([uid, toId]);
    return { id: id, me: true, text: text, t: now };
  });
}

/** Ambil percakapan (80 pesan terakhir). after = id pesan terakhir yang sudah dimiliki klien. */
function socialMessages(token, withId, after) {
  const uid = socUid_(token);
  withId = String(withId || '');
  const fr = socNeedFriend_(uid, withId);
  const sh = regSheet_(SOC.MSG);
  let list = [];
  if (sh.getLastRow() > 1) {
    const found = sh.createTextFinder(socKey_(uid, withId)).matchEntireCell(true).findAll();
    const idx = found.map(r => r.getRow()).filter(r => r > 1).sort((a, b) => a - b).slice(-SOC_CFG.HISTORY);
    if (idx.length) {
      const min = idx[0], vals = sh.getRange(min, 1, sh.getLastRow() - min + 1, 6).getValues(), want = {};
      idx.forEach(r => want[r] = 1);
      vals.forEach((v, i) => {
        if (want[min + i]) list.push({ id: String(v[0]), me: String(v[2]) === uid, text: String(v[4]), t: Number(v[5]) });
      });
    }
  }
  if (after) {
    const k = list.findIndex(m => m.id === String(after));
    if (k >= 0) list = list.slice(k + 1);
  }
  if (socUn_(fr, uid) > 0) {
    withLock_(() => {
      const f = socFind_(socRows_(), uid, withId);
      if (f) {
        regSheet_(SOC.FR).getRange(f.row, f.a === uid ? 6 : 7).setValue(0);
        socBump_([uid, withId]);
      }
    });
  }
  return { msgs: list, peerUnread: socUn_(fr, withId) };
}