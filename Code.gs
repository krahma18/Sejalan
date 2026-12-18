/**
 * Sejalan - backend Google Apps Script (container-bound ke Google Sheets).
 *
 * Cara pakai singkat (detail ada di README.md):
 * 1. Buka Google Sheets kosong > Extensions > Apps Script, tempel seluruh file ini.
 * 2. Jalankan fungsi setup() sekali (izinkan akses). Lihat kode undangan admin di sheet "Config".
 * 3. Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone".
 * 4. Salin URL /exec ke config.js di front end.
 */

var ROLES = ['pengguna', 'keluarga', 'relawan', 'admin'];
var ROLE_LABEL = { pengguna: 'Pengguna kursi roda', keluarga: 'Keluarga atau pendamping', relawan: 'Relawan pengisi data', admin: 'Admin' };
var TYPES = ['Restoran', 'Perbelanjaan', 'Wisata & rekreasi', 'Tempat ibadah'];
var CITIES = ['Jakarta Pusat', 'Jakarta Utara', 'Jakarta Barat', 'Jakarta Selatan', 'Jakarta Timur', 'Kepulauan Seribu', 'Tangerang', 'Depok', 'Bekasi', 'Bogor'];
var DAY = 86400000;
var TOKEN_TTL = 30 * DAY;
var REVIEW_COOLDOWN = DAY;

var HEADERS = {
  Places: ['id', 'code', 'name', 'type', 'sub', 'city', 'address', 'rating', 'count', 'km', 'updatedAt', 'isNew', 'status', 'by'],
  Questions: ['id', 'text', 'w', 'active', 'order'],
  Votes: ['placeId', 'qid', 'ya', 'sebagian', 'tidak'],
  Reviews: ['id', 'placeId', 'userId', 'userName', 'role', 'rating', 'text', 'answers', 'createdAt'],
  Users: ['id', 'name', 'email', 'salt', 'hash', 'role', 'points', 'reviewTotal', 'token', 'tokenAt', 'createdAt'],
  Config: ['key', 'value']
};

var SEED_QUESTIONS = [
  ['q0', 'Apakah pintu masuk bebas tangga atau ada ramp?', 5, true],
  ['q1', 'Apakah lebar pintu cukup untuk kursi roda (sekitar 90 cm)?', 4, true],
  ['q2', 'Apakah ada lift atau jalur miring ke semua lantai?', 4, true],
  ['q3', 'Apakah ada toilet yang bisa dimasuki kursi roda?', 4, true],
  ['q4', 'Apakah ada tempat parkir khusus difabel?', 3, true],
  ['q5', 'Apakah lantai dan jalur di dalam rata dan tidak licin?', 3, true],
  ['q6', 'Apakah meja atau kasir bisa dijangkau dari kursi roda?', 2, false],
  ['q7', 'Apakah petugas siap membantu jika diperlukan?', 2, false]
];

/* ============ SETUP (jalankan sekali dari editor) ============ */

function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  var def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);

  var places = getSheet_('Places');
  if (places.getLastRow() <= 1) {
    var now = Date.now();
    var rows = SEED_PLACES.map(function (p) {
      return [p.id, p.code, p.name, p.type, p.sub, p.city, p.address, p.rating, p.count, p.km, now - p.days * DAY, false, 'verified', ''];
    });
    places.getRange(2, 1, rows.length, HEADERS.Places.length).setValues(rows);
  }
  var qs = getSheet_('Questions');
  if (qs.getLastRow() <= 1) {
    var qrows = SEED_QUESTIONS.map(function (q, i) { return [q[0], q[1], q[2], q[3], i + 1]; });
    qs.getRange(2, 1, qrows.length, 5).setValues(qrows);
  }
  var votes = getSheet_('Votes');
  if (votes.getLastRow() <= 1) {
    var vrows = [];
    Object.keys(SEED_VOTES).forEach(function (pid) {
      Object.keys(SEED_VOTES[pid]).forEach(function (qid) {
        var v = SEED_VOTES[pid][qid];
        vrows.push([Number(pid), qid, v[0], v[1], v[2]]);
      });
    });
    votes.getRange(2, 1, vrows.length, 5).setValues(vrows);
  }
  var cfg = getSheet_('Config');
  if (!getConfig_('inviteCode')) {
    cfg.appendRow(['inviteCode', 'ADMIN-' + Utilities.getUuid().replace(/-/g, '').substring(0, 8).toUpperCase()]);
  }
  CacheService.getScriptCache().remove('boot');
  Logger.log('Setup selesai. Kode undangan admin ada di sheet Config (baris inviteCode).');
}

/** Hapus semua data suara contoh (seed) agar skor hanya berasal dari ulasan nyata. */
function clearDemoVotes() {
  var sh = getSheet_('Votes');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS.Votes.length).clearContent();
  CacheService.getScriptCache().remove('boot');
}

/* ============ HTTP ============ */

function doGet(e) {
  try {
    var action = (e && e.parameter && e.parameter.action) || 'bootstrap';
    if (action === 'ping') return out_({ ok: true, time: Date.now() });
    if (action === 'bootstrap') return out_({ ok: true, data: bootstrap_() });
    return out_({ ok: false, error: 'Aksi tidak dikenal.' });
  } catch (err) {
    return out_({ ok: false, error: 'Terjadi kesalahan server.' }, err);
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    var req = JSON.parse(e.postData.contents || '{}');
    var action = String(req.action || '');
    var publicActions = { register: 1, login: 1, reviews: 1 };
    var user = null;
    if (!publicActions[action] || action === 'reviews') user = userByToken_(req.token);
    if (!publicActions[action] && !user) return out_({ ok: false, error: 'Sesi berakhir. Silakan masuk lagi.', code: 'auth' });
    lock.waitLock(20000);
    var fn = HANDLERS[action];
    if (!fn) return out_({ ok: false, error: 'Aksi tidak dikenal.' });
    return out_(fn(req, user));
  } catch (err) {
    var msg = err && err.userMessage;
    return out_({ ok: false, error: msg || 'Terjadi kesalahan server.' }, msg ? null : err);
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function out_(obj, err) {
  if (err) console.error(err && err.stack ? err.stack : String(err));
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function fail_(msg) { var e = new Error(msg); e.userMessage = msg; throw e; }

/* ============ SHEET HELPERS ============ */

function getSheet_(name) {
  var sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) fail_('Sheet "' + name + '" belum ada. Jalankan setup() dulu.');
  return sh;
}
function readRows_(name) {
  var sh = getSheet_(name), h = HEADERS[name];
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var vals = sh.getRange(2, 1, n, h.length).getValues();
  return vals.map(function (r, i) {
    var o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = r[j]; });
    return o;
  });
}
function appendRow_(name, obj) {
  var h = HEADERS[name];
  getSheet_(name).appendRow(h.map(function (k) { return obj[k] === undefined ? '' : obj[k]; }));
}
function updateCells_(name, row, patch) {
  var sh = getSheet_(name), h = HEADERS[name];
  Object.keys(patch).forEach(function (k) {
    var c = h.indexOf(k);
    if (c >= 0) sh.getRange(row, c + 1).setValue(patch[k]);
  });
}
function deleteRows_(name, rowNumbers) {
  var sh = getSheet_(name);
  rowNumbers.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
}
function getConfig_(key) {
  var rows = readRows_('Config');
  for (var i = 0; i < rows.length; i++) if (rows[i].key === key) return String(rows[i].value);
  return '';
}
function clearCache_() { CacheService.getScriptCache().remove('boot'); }

/** Cegah sel dibaca sebagai rumus (=, +, -, @) saat teks dari pengguna disimpan. */
function safe_(s) {
  s = String(s === undefined || s === null ? '' : s);
  return /^[=+\-@\t\r]/.test(s) ? ' ' + s : s;
}
function clean_(s, max) { return safe_(String(s || '').replace(/[\u0000-\u001f]+/g, ' ').trim().substring(0, max)); }

/* ============ BOOTSTRAP (publik) ============ */

function bootstrap_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('boot');
  if (hit) return JSON.parse(hit);

  var now = Date.now();
  var places = readRows_('Places').map(function (p) {
    return {
      id: p.id, code: p.code, name: p.name, type: p.type, sub: p.sub, city: p.city, address: p.address,
      rating: Number(p.rating) || 0, count: Number(p.count) || 0, km: Number(p.km) || 0,
      days: Math.max(0, Math.floor((now - Number(p.updatedAt || now)) / DAY)),
      isNew: p.isNew === true || p.isNew === 'TRUE', status: p.status, by: p.by
    };
  });
  var questions = readRows_('Questions').sort(function (a, b) { return a.order - b.order; }).map(function (q) {
    return { id: q.id, text: q.text, w: Number(q.w), active: q.active === true || q.active === 'TRUE' };
  });
  var votes = {};
  readRows_('Votes').forEach(function (v) {
    if (v.placeId === '' || !v.qid) return;
    (votes[v.placeId] = votes[v.placeId] || {})[v.qid] = [Number(v.ya) || 0, Number(v.sebagian) || 0, Number(v.tidak) || 0];
  });
  var added = {};
  readRows_('Reviews').forEach(function (r) { (added[r.placeId] = added[r.placeId] || []).push(Number(r.rating)); });
  var data = { places: places, questions: questions, votes: votes, added: added };
  try { cache.put('boot', JSON.stringify(data), 120); } catch (e) {}
  return data;
}

/* ============ AUTH ============ */

function toHex_(bytes) {
  return bytes.map(function (b) { return ('0' + ((b < 0 ? b + 256 : b)).toString(16)).slice(-2); }).join('');
}
function hashPw_(pw, salt) {
  var h = salt + pw;
  for (var i = 0; i < 300; i++) h = toHex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt + pw, Utilities.Charset.UTF_8));
  return 'h' + h;
}
function newSalt_() { return 's' + Utilities.getUuid().replace(/-/g, '').substring(0, 16); }
function newToken_() { return Utilities.getUuid() + '-' + Utilities.getUuid(); }

function userByToken_(token) {
  token = String(token || '');
  if (token.length < 40) return null;
  var rows = readRows_('Users');
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].token === token) return (Date.now() - Number(rows[i].tokenAt) < TOKEN_TTL) ? rows[i] : null;
  }
  return null;
}
function userOut_(u) {
  return { id: u.id, name: u.name, email: u.email, role: u.role, points: Number(u.points) || 0, reviewTotal: Number(u.reviewTotal) || 0 };
}
function historyOf_(u) {
  var places = {};
  readRows_('Places').forEach(function (p) { places[p.id] = p.name; });
  return readRows_('Reviews').filter(function (r) { return r.userId === u.id; })
    .sort(function (a, b) { return b.createdAt - a.createdAt; }).slice(0, 4)
    .map(function (r) { return { name: places[r.placeId] || 'Tempat', at: Number(r.createdAt), pts: pointsOf_(r) }; });
}
function pointsOf_(r) {
  var n = 0;
  try { n = Object.keys(JSON.parse(r.answers || '{}')).length; } catch (e) {}
  return 10 + n * 2;
}

/* ============ HANDLERS ============ */

var HANDLERS = {
  register: function (req) {
    var name = clean_(req.name, 60);
    var email = safe_(String(req.email || '').trim().toLowerCase().substring(0, 120));
    var pw = String(req.password || '');
    var role = String(req.role || 'pengguna');
    if (name.length < 2) fail_('Nama lengkap wajib diisi.');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) fail_('Format email belum benar.');
    if (pw.length < 8 || pw.length > 100) fail_('Kata sandi minimal 8 karakter.');
    if (ROLES.indexOf(role) < 0) fail_('Peran tidak dikenal.');
    if (role === 'admin') {
      var code = getConfig_('inviteCode');
      if (!code || String(req.code || '').trim().toUpperCase() !== code.toUpperCase()) fail_('Kode undangan tidak cocok. Periksa lagi kode dari pengelola.');
    }
    var users = readRows_('Users');
    for (var i = 0; i < users.length; i++) if (users[i].email === email) fail_('Email ini sudah terdaftar. Silakan masuk.');
    var salt = newSalt_(), token = newToken_(), now = Date.now();
    var u = { id: 'u' + now + Math.floor(Math.random() * 1000), name: name, email: email, salt: salt, hash: hashPw_(pw, salt), role: role, points: 0, reviewTotal: 0, token: token, tokenAt: now, createdAt: now };
    appendRow_('Users', u);
    return { ok: true, token: token, user: userOut_(u), history: [] };
  },

  login: function (req) {
    var email = safe_(String(req.email || '').trim().toLowerCase().substring(0, 120));
    var pw = String(req.password || '');
    var cache = CacheService.getScriptCache(), key = 'fail:' + email;
    if (Number(cache.get(key) || 0) >= 8) fail_('Terlalu banyak percobaan. Coba lagi dalam 15 menit.');
    var users = readRows_('Users'), u = null;
    for (var i = 0; i < users.length; i++) if (users[i].email === email) { u = users[i]; break; }
    if (!u || hashPw_(pw, u.salt) !== u.hash) {
      cache.put(key, String(Number(cache.get(key) || 0) + 1), 900);
      fail_('Email atau kata sandi tidak cocok.');
    }
    cache.remove(key);
    var token = newToken_(), now = Date.now();
    updateCells_('Users', u._row, { token: token, tokenAt: now });
    return { ok: true, token: token, user: userOut_(u), history: historyOf_(u) };
  },

  me: function (req, user) {
    return { ok: true, user: userOut_(user), history: historyOf_(user) };
  },

  reviews: function (req, user) {
    var pid = Number(req.placeId);
    var list = readRows_('Reviews').filter(function (r) { return r.placeId === pid; })
      .sort(function (a, b) { return b.createdAt - a.createdAt; }).slice(0, 30)
      .map(function (r) {
        return { name: r.userName, role: ROLE_LABEL[r.role] || r.role, rating: Number(r.rating), text: r.text, at: Number(r.createdAt), mine: !!user && r.userId === user.id };
      });
    return { ok: true, reviews: list };
  },

  submitReview: function (req, user) {
    var pid = Number(req.placeId), rating = Number(req.rating);
    var place = readRows_('Places').filter(function (p) { return p.id === pid; })[0];
    if (!place) fail_('Tempat tidak ditemukan.');
    if (!(rating >= 1 && rating <= 5) || rating % 1 !== 0) fail_('Pilih rating bintang dulu sebelum mengirim ulasan.');
    var text = clean_(req.text, 1000);
    var now = Date.now();
    var reviews = readRows_('Reviews');
    for (var i = 0; i < reviews.length; i++) {
      var r = reviews[i];
      if (r.placeId === pid && r.userId === user.id && now - Number(r.createdAt) < REVIEW_COOLDOWN) fail_('Anda sudah mengulas tempat ini dalam 24 jam terakhir.');
    }
    var active = {};
    readRows_('Questions').forEach(function (q) { if (q.active === true || q.active === 'TRUE') active[q.id] = true; });
    var ans = {}, given = req.answers || {};
    var IDX = { 'Ya': 2, 'Sebagian': 3, 'Tidak': 4 };
    Object.keys(given).forEach(function (qid) { if (active[qid] && IDX[given[qid]]) ans[qid] = given[qid]; });

    // perbarui suara per pertanyaan
    var voteRows = readRows_('Votes').filter(function (v) { return v.placeId === pid; });
    var sh = getSheet_('Votes');
    Object.keys(ans).forEach(function (qid) {
      var row = voteRows.filter(function (v) { return v.qid === qid; })[0];
      if (row) {
        var c = IDX[ans[qid]];
        sh.getRange(row._row, c + 1).setValue((Number(c === 2 ? row.ya : c === 3 ? row.sebagian : row.tidak) || 0) + 1);
      } else {
        sh.appendRow([pid, qid, ans[qid] === 'Ya' ? 1 : 0, ans[qid] === 'Sebagian' ? 1 : 0, ans[qid] === 'Tidak' ? 1 : 0]);
      }
    });
    appendRow_('Reviews', { id: 'r' + now + Math.floor(Math.random() * 1000), placeId: pid, userId: user.id, userName: user.name, role: user.role, rating: rating, text: text, answers: JSON.stringify(ans), createdAt: now });
    updateCells_('Places', place._row, { updatedAt: now });
    var gain = 10 + Object.keys(ans).length * 2;
    var u = { points: (Number(user.points) || 0) + gain, reviewTotal: (Number(user.reviewTotal) || 0) + 1 };
    updateCells_('Users', user._row, u);
    clearCache_();
    user.points = u.points; user.reviewTotal = u.reviewTotal;
    return { ok: true, gain: gain, user: userOut_(user), history: historyOf_(user) };
  },

  addPlace: function (req, user) {
    var name = clean_(req.name, 100);
    var type = String(req.type || ''), city = String(req.city || '');
    if (name.length < 2) fail_('Nama tempat wajib diisi.');
    if (TYPES.indexOf(type) < 0) fail_('Tipe tempat tidak valid.');
    if (CITIES.indexOf(city) < 0) fail_('Wilayah tidak valid.');
    var places = readRows_('Places'), maxId = 1000;
    places.forEach(function (p) {
      if (Number(p.id) > maxId) maxId = Number(p.id);
      if (String(p.name).toLowerCase() === name.toLowerCase() && p.city === city) fail_('Tempat ini sudah ada di daftar.');
    });
    var id = maxId + 1;
    var sub = type === 'Restoran' ? 'Restoran' : type === 'Perbelanjaan' ? 'Pusat belanja' : type === 'Tempat ibadah' ? 'Tempat ibadah' : 'Wisata';
    var p = { id: id, code: 'BARU-' + ('0000' + id).slice(-4), name: name, type: type, sub: sub, city: city, address: clean_(req.address, 200), rating: 0, count: 0, km: 5, updatedAt: Date.now(), isNew: true, status: user.role === 'admin' ? 'verified' : 'pending', by: user.name };
    appendRow_('Places', p);
    clearCache_();
    return { ok: true, place: { id: id } };
  },

  approvePlace: function (req, user) {
    needAdmin_(user);
    var p = readRows_('Places').filter(function (x) { return x.id === Number(req.id) && (x.isNew === true || x.isNew === 'TRUE'); })[0];
    if (!p) fail_('Tempat tidak ditemukan.');
    updateCells_('Places', p._row, { status: 'verified' });
    clearCache_();
    return { ok: true };
  },

  removePlace: function (req, user) {
    needAdmin_(user);
    var id = Number(req.id);
    var p = readRows_('Places').filter(function (x) { return x.id === id && (x.isNew === true || x.isNew === 'TRUE'); })[0];
    if (!p) fail_('Hanya tempat tambahan pengguna yang bisa dihapus.');
    deleteRows_('Votes', readRows_('Votes').filter(function (v) { return v.placeId === id; }).map(function (v) { return v._row; }));
    deleteRows_('Reviews', readRows_('Reviews').filter(function (v) { return v.placeId === id; }).map(function (v) { return v._row; }));
    deleteRows_('Places', [p._row]);
    clearCache_();
    return { ok: true };
  },

  saveQuestions: function (req, user) {
    needAdmin_(user);
    var list = req.questions;
    if (!Array.isArray(list) || list.length < 1 || list.length > 40) fail_('Daftar pertanyaan tidak valid.');
    var seen = {}, rows = [], anyActive = false;
    list.forEach(function (q, i) {
      var id = String(q.id || '');
      if (!/^q\d{1,4}$/.test(id) || seen[id]) fail_('ID pertanyaan tidak valid.');
      seen[id] = true;
      var text = clean_(q.text, 300), w = Math.round(Number(q.w));
      if (!text) fail_('Teks pertanyaan tidak boleh kosong.');
      if (!(w >= 1 && w <= 5)) fail_('Bobot harus 1 sampai 5.');
      if (q.active === true) anyActive = true;
      rows.push([id, text, w, q.active === true, i + 1]);
    });
    if (!anyActive) fail_('Minimal satu pertanyaan harus aktif.');
    var sh = getSheet_('Questions');
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 5).clearContent();
    sh.getRange(2, 1, rows.length, 5).setValues(rows);
    clearCache_();
    return { ok: true };
  },

  admins: function (req, user) {
    needAdmin_(user);
    var list = readRows_('Users').filter(function (u) { return u.role === 'admin'; })
      .map(function (u) { return { name: u.name, email: u.email, status: 'Aktif' }; });
    return { ok: true, admins: list };
  }
};

function needAdmin_(user) { if (!user || user.role !== 'admin') fail_('Hanya admin yang boleh melakukan ini.'); }

/* ============ DATA AWAL (dari prototipe) ============ */
var SEED_PLACES = [
 {
  "id": 1,
  "code": "JBD-00009",
  "name": "Plaza Indonesia",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Pusat",
  "address": "Jl. M.H. Thamrin Kav. 28-30, Jakarta Pusat",
  "rating": 4.7,
  "count": 86,
  "km": 3.1,
  "days": 3
 },
 {
  "id": 2,
  "code": "JBD-00001",
  "name": "Grand Indonesia Mall",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Pusat",
  "address": "Jl. M.H. Thamrin No. 1, Jakarta Pusat",
  "rating": 4.7,
  "count": 142,
  "km": 3.2,
  "days": 6
 },
 {
  "id": 3,
  "code": "JBD-00015",
  "name": "Sushi Go!",
  "type": "Restoran",
  "sub": "Sushi",
  "city": "Bekasi",
  "address": "Summarecon Mall Bekasi, Lantai 2, Jl. Ahmad Yani, Bekasi Utara, Bekasi",
  "rating": 4.4,
  "count": 27,
  "km": 18.4,
  "days": 1
 },
 {
  "id": 4,
  "code": "JBD-00003",
  "name": "Mall Thamrin City",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Pusat",
  "address": "Jl. Kebon Kacang Raya No. 29-31, Jakarta Pusat",
  "rating": 4.4,
  "count": 38,
  "km": 3.6,
  "days": 12
 },
 {
  "id": 5,
  "code": "JBD-00025",
  "name": "Kluwih Sunda Authentic",
  "type": "Restoran",
  "sub": "Casual Dining",
  "city": "Bogor",
  "address": "Jl. Bina Marga I No. 12, Bogor Timur, Bogor",
  "rating": 4.4,
  "count": 11,
  "km": 52.0,
  "days": 9
 },
 {
  "id": 6,
  "code": "JBD-00016",
  "name": "Tom Sushi",
  "type": "Restoran",
  "sub": "Jepang",
  "city": "Bekasi",
  "address": "Grand Galaxy Park, Lantai Ground, Jl. Grand Galaxy Boulevard, Bekasi Selatan, Bekasi",
  "rating": 3.8,
  "count": 9,
  "km": 20.1,
  "days": 20
 },
 {
  "id": 7,
  "code": "JBD-00030",
  "name": "Midori",
  "type": "Restoran",
  "sub": "Jepang",
  "city": "Bogor",
  "address": "Jl. Pajajaran No. 53, Bogor Tengah, Bogor",
  "rating": 4,
  "count": 5,
  "km": 51.2,
  "days": 2
 },
 {
  "id": 8,
  "code": "JBD-04201",
  "name": "Monumen Nasional",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.6,
  "count": 190,
  "km": 5.6,
  "days": 30
 },
 {
  "id": 9,
  "code": "JBD-04211",
  "name": "Museum Nasional",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.6,
  "count": 164,
  "km": 3.9,
  "days": 8
 },
 {
  "id": 10,
  "code": "JBD-04241",
  "name": "Taman Ismail Marzuki",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.6,
  "count": 123,
  "km": 3.5,
  "days": 28
 },
 {
  "id": 11,
  "code": "JBD-04224",
  "name": "Perpustakaan Nasional",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.7,
  "count": 104,
  "km": 2.6,
  "days": 14
 },
 {
  "id": 12,
  "code": "JBD-04190",
  "name": "Galeri Nasional Indonesia",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.6,
  "count": 23,
  "km": 6.2,
  "days": 16
 },
 {
  "id": 13,
  "code": "JBD-04248",
  "name": "Taman Suropati",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.6,
  "count": 80,
  "km": 6.8,
  "days": 2
 },
 {
  "id": 14,
  "code": "JBD-04244",
  "name": "Taman Menteng",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.5,
  "count": 132,
  "km": 3.1,
  "days": 19
 },
 {
  "id": 15,
  "code": "JBD-04242",
  "name": "Taman Lapangan Banteng",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.7,
  "count": 54,
  "km": 6.3,
  "days": 29
 },
 {
  "id": 16,
  "code": "JBD-04182",
  "name": "Masjid Istiqlal",
  "type": "Tempat ibadah",
  "sub": "Tempat ibadah",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.7,
  "count": 207,
  "km": 4.2,
  "days": 8
 },
 {
  "id": 17,
  "code": "JBD-04180",
  "name": "Gereja Katedral",
  "type": "Tempat ibadah",
  "sub": "Tempat ibadah",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4.8,
  "count": 24,
  "km": 4.0,
  "days": 7
 },
 {
  "id": 18,
  "code": "JBD-00007",
  "name": "Pasar Tanah Abang",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 4,
  "count": 221,
  "km": 5.5,
  "days": 14
 },
 {
  "id": 19,
  "code": "JBD-00010",
  "name": "Wisata Kuliner Pecenongan",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Pusat",
  "address": "",
  "rating": 5,
  "count": 89,
  "km": 7.7,
  "days": 30
 },
 {
  "id": 20,
  "code": "JBD-04199",
  "name": "Kota Tua",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.6,
  "count": 123,
  "km": 11.9,
  "days": 16
 },
 {
  "id": 21,
  "code": "JBD-04206",
  "name": "Museum Fatahillah",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.4,
  "count": 206,
  "km": 11.7,
  "days": 3
 },
 {
  "id": 22,
  "code": "JBD-04204",
  "name": "Museum Bank Indonesia",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.7,
  "count": 25,
  "km": 10.3,
  "days": 11
 },
 {
  "id": 23,
  "code": "JBD-04220",
  "name": "Museum Wayang",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.5,
  "count": 137,
  "km": 10.4,
  "days": 19
 },
 {
  "id": 24,
  "code": "JBD-04210",
  "name": "Museum MACAN",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.5,
  "count": 64,
  "km": 9.0,
  "days": 8
 },
 {
  "id": 25,
  "code": "JBD-04193",
  "name": "Jakarta Aquarium dan Safari",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.6,
  "count": 44,
  "km": 12.1,
  "days": 5
 },
 {
  "id": 26,
  "code": "JBD-04234",
  "name": "Skyrink - Mall Taman Anggrek",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.5,
  "count": 98,
  "km": 13.1,
  "days": 4
 },
 {
  "id": 27,
  "code": "JBD-04181",
  "name": "Klenteng Jin De Yuan",
  "type": "Tempat ibadah",
  "sub": "Tempat ibadah",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.5,
  "count": 35,
  "km": 11.5,
  "days": 17
 },
 {
  "id": 28,
  "code": "JBD-00008",
  "name": "Pecinan Glodok",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.3,
  "count": 33,
  "km": 12.5,
  "days": 1
 },
 {
  "id": 29,
  "code": "JBD-00004",
  "name": "Pasar Petak Sembilan",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Barat",
  "address": "",
  "rating": 4.4,
  "count": 78,
  "km": 10.6,
  "days": 4
 },
 {
  "id": 30,
  "code": "JBD-04240",
  "name": "Taman Impian Jaya Ancol",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Utara",
  "address": "",
  "rating": 4.5,
  "count": 177,
  "km": 13.8,
  "days": 24
 },
 {
  "id": 31,
  "code": "JBD-04187",
  "name": "Dunia Fantasi",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Utara",
  "address": "",
  "rating": 4.6,
  "count": 185,
  "km": 10.7,
  "days": 3
 },
 {
  "id": 32,
  "code": "JBD-04222",
  "name": "Pantai Ancol",
  "type": "Wisata & rekreasi",
  "sub": "Bahari",
  "city": "Jakarta Utara",
  "address": "",
  "rating": 4.4,
  "count": 29,
  "km": 9.4,
  "days": 17
 },
 {
  "id": 33,
  "code": "JBD-04253",
  "name": "Wisata Alam Mangrove Angke",
  "type": "Wisata & rekreasi",
  "sub": "Cagar Alam",
  "city": "Jakarta Utara",
  "address": "",
  "rating": 4.3,
  "count": 108,
  "km": 12.4,
  "days": 8
 },
 {
  "id": 34,
  "code": "JBD-04251",
  "name": "Waterboom PIK",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Utara",
  "address": "",
  "rating": 4.4,
  "count": 87,
  "km": 13.6,
  "days": 20
 },
 {
  "id": 35,
  "code": "JBD-00005",
  "name": "Pasar Seni",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Utara",
  "address": "",
  "rating": 4.4,
  "count": 114,
  "km": 11.9,
  "days": 6
 },
 {
  "id": 36,
  "code": "JBD-04245",
  "name": "TMII (Taman Mini Indonesia Indah)",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Timur",
  "address": "",
  "rating": 4.5,
  "count": 100,
  "km": 14.8,
  "days": 30
 },
 {
  "id": 37,
  "code": "JBD-04235",
  "name": "SnowBay Waterpark",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Timur",
  "address": "",
  "rating": 4.3,
  "count": 54,
  "km": 16.0,
  "days": 8
 },
 {
  "id": 38,
  "code": "JBD-04185",
  "name": "Bumi Perkemahan Cibubur",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Timur",
  "address": "",
  "rating": 4.5,
  "count": 117,
  "km": 18.8,
  "days": 24
 },
 {
  "id": 39,
  "code": "JBD-04197",
  "name": "Kebun Binatang Ragunan",
  "type": "Wisata & rekreasi",
  "sub": "Cagar Alam",
  "city": "Jakarta Selatan",
  "address": "",
  "rating": 4.5,
  "count": 253,
  "km": 10.6,
  "days": 24
 },
 {
  "id": 40,
  "code": "JBD-04233",
  "name": "Setu Babakan",
  "type": "Wisata & rekreasi",
  "sub": "Budaya",
  "city": "Jakarta Selatan",
  "address": "",
  "rating": 4.4,
  "count": 27,
  "km": 14.1,
  "days": 2
 },
 {
  "id": 41,
  "code": "JBD-04239",
  "name": "Taman Hutan Tebet",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Selatan",
  "address": "",
  "rating": 4.4,
  "count": 137,
  "km": 13.3,
  "days": 20
 },
 {
  "id": 42,
  "code": "JBD-04198",
  "name": "Kidzania",
  "type": "Wisata & rekreasi",
  "sub": "Taman Hiburan",
  "city": "Jakarta Selatan",
  "address": "",
  "rating": 4.6,
  "count": 73,
  "km": 10.8,
  "days": 28
 },
 {
  "id": 43,
  "code": "JBD-00006",
  "name": "Pasar Taman Puring",
  "type": "Perbelanjaan",
  "sub": "Pusat belanja",
  "city": "Jakarta Selatan",
  "address": "",
  "rating": 4.4,
  "count": 28,
  "km": 8.5,
  "days": 7
 },
 {
  "id": 44,
  "code": "JBD-04230",
  "name": "Pulau Tidung",
  "type": "Wisata & rekreasi",
  "sub": "Bahari",
  "city": "Kepulauan Seribu",
  "address": "",
  "rating": 4.5,
  "count": 114,
  "km": 58.9,
  "days": 14
 },
 {
  "id": 45,
  "code": "JBD-04225",
  "name": "Pulau Bidadari",
  "type": "Wisata & rekreasi",
  "sub": "Bahari",
  "city": "Kepulauan Seribu",
  "address": "",
  "rating": 4.6,
  "count": 71,
  "km": 41.7,
  "days": 3
 },
 {
  "id": 46,
  "code": "JBD-00049",
  "name": "1/15 Coffee",
  "type": "Restoran",
  "sub": "Cafe",
  "city": "Jakarta Pusat",
  "address": "Jl. Dr. Kusuma Atmaja No. 79, Thamrin, Jakarta",
  "rating": 4.3,
  "count": 95,
  "km": 3.5,
  "days": 5
 },
 {
  "id": 47,
  "code": "JBD-00059",
  "name": "Al Jazeerah Signature",
  "type": "Restoran",
  "sub": "Arabian",
  "city": "Jakarta Pusat",
  "address": "Jl. Johar No. 8, Menteng, Jakarta",
  "rating": 4.3,
  "count": 143,
  "km": 6.4,
  "days": 27
 },
 {
  "id": 48,
  "code": "JBD-00064",
  "name": "Aromanis Restaurant",
  "type": "Restoran",
  "sub": "Indonesian",
  "city": "Jakarta Pusat",
  "address": "Jl. Johar No. 1, Menteng, Jakarta",
  "rating": 4.1,
  "count": 48,
  "km": 6.0,
  "days": 15
 },
 {
  "id": 49,
  "code": "JBD-00080",
  "name": "Bakmi Roxy",
  "type": "Restoran",
  "sub": "Bakmi",
  "city": "Jakarta Pusat",
  "address": "Jl. Cikini Raya No. 55, Cikini, Jakarta",
  "rating": 3.3,
  "count": 26,
  "km": 5.3,
  "days": 17
 },
 {
  "id": 50,
  "code": "JBD-00051",
  "name": "3 Wise Monkeys",
  "type": "Restoran",
  "sub": "Jepang",
  "city": "Jakarta Selatan",
  "address": "Jl. Senopati No. 46, Senopati, Jakarta",
  "rating": 4.2,
  "count": 6,
  "km": 15.9,
  "days": 7
 },
 {
  "id": 51,
  "code": "JBD-00053",
  "name": "7 Speed Coffee",
  "type": "Restoran",
  "sub": "Café",
  "city": "Jakarta Selatan",
  "address": "Jl. Kemang Utara Raya No. 33-1, Kemang, Jakarta",
  "rating": 4.4,
  "count": 33,
  "km": 8.5,
  "days": 3
 },
 {
  "id": 52,
  "code": "JBD-00063",
  "name": "Aoki Japanese Cuisine - Hotel Gran Mahakam",
  "type": "Restoran",
  "sub": "Sushi",
  "city": "Jakarta Selatan",
  "address": "Hotel Gran Mahakam, Jl. Mahakam I No. 8, Blok M, Jakarta",
  "rating": 4.1,
  "count": 108,
  "km": 7.4,
  "days": 26
 },
 {
  "id": 53,
  "code": "JBD-00069",
  "name": "BEAU Bakery",
  "type": "Restoran",
  "sub": "Bakery",
  "city": "Jakarta Selatan",
  "address": "Jl. Cikajang No. 29, Senopati, Jakarta",
  "rating": 4.2,
  "count": 124,
  "km": 10.2,
  "days": 2
 },
 {
  "id": 54,
  "code": "JBD-00058",
  "name": "Akatama",
  "type": "Restoran",
  "sub": "Jepang",
  "city": "Jakarta Utara",
  "address": "PIK Avenue Mall, Lantai Ground, Jl. Pantai Indah Kapuk, Pantai Indah Kapuk, Jakarta",
  "rating": 4.1,
  "count": 35,
  "km": 9.5,
  "days": 4
 },
 {
  "id": 55,
  "code": "JBD-00076",
  "name": "Bakmi Karet Asiu",
  "type": "Restoran",
  "sub": "Bakmi",
  "city": "Jakarta Utara",
  "address": "Jl. Kopyor Raya, Blok Q1 No. 10, Kelapa Gading, Jakarta",
  "rating": 4.1,
  "count": 67,
  "km": 9.1,
  "days": 12
 },
 {
  "id": 56,
  "code": "JBD-00082",
  "name": "Bakmi Tan",
  "type": "Restoran",
  "sub": "Bakmi",
  "city": "Jakarta Utara",
  "address": "Jl. Muara Karang Raya, Pluit, Jakarta",
  "rating": 3.7,
  "count": 30,
  "km": 13.5,
  "days": 23
 },
 {
  "id": 57,
  "code": "JBD-00052",
  "name": "3rd Place - Posto Dormire Hotel",
  "type": "Restoran",
  "sub": "Barat",
  "city": "Jakarta Barat",
  "address": "Posto Dormire Hotel, Jl. Dr. Susilo Raya No. 3, Grogol, Jakarta",
  "rating": 4.1,
  "count": 81,
  "km": 12.5,
  "days": 15
 },
 {
  "id": 58,
  "code": "JBD-00142",
  "name": "Genki Sushi",
  "type": "Restoran",
  "sub": "Jepang",
  "city": "Jakarta Barat",
  "address": "Lippo Mall Puri @ The St. Moritz, Lantai Lower Ground, Jl. Puri Indah Boulevard Blok U No. 1, Puri Indah, Jakarta",
  "rating": 4.1,
  "count": 49,
  "km": 10.2,
  "days": 21
 },
 {
  "id": 59,
  "code": "JBD-00056",
  "name": "Abura Soba Yamatoten",
  "type": "Restoran",
  "sub": "Jepang",
  "city": "Jakarta Barat",
  "address": "Lippo Mall Puri @ The St. Moritz, Jl. Puri Indah Boulevard Blok U No. 1, Puri Indah, Jakarta",
  "rating": 3.8,
  "count": 76,
  "km": 10.6,
  "days": 8
 },
 {
  "id": 60,
  "code": "JBD-00054",
  "name": "AEON Sushi",
  "type": "Restoran",
  "sub": "Sushi",
  "city": "Jakarta Timur",
  "address": "AEON Mall, Lantai Ground Jl. Jakarta Garden City, Cakung, Jakarta",
  "rating": 4.3,
  "count": 149,
  "km": 13.7,
  "days": 15
 },
 {
  "id": 61,
  "code": "JBD-00176",
  "name": "Ichiban Sushi",
  "type": "Restoran",
  "sub": "Sushi",
  "city": "Jakarta Timur",
  "address": "Mall@Bassura City, Lantai Ground, Jl. Jendral Basuki Rahmat No. 1, Jatinegara, Jakarta",
  "rating": 3.5,
  "count": 72,
  "km": 13.2,
  "days": 1
 },
 {
  "id": 62,
  "code": "JBD-04149",
  "name": "Dolce e Salato",
  "type": "Restoran",
  "sub": "Pizza",
  "city": "Tangerang",
  "address": "Jl. Alam Sutera Boulevard Alam Sutera, Serpong Utara, Tangerang",
  "rating": 4,
  "count": 106,
  "km": 34.0,
  "days": 13
 },
 {
  "id": 63,
  "code": "JBD-04142",
  "name": "A Paw Noodle House",
  "type": "Restoran",
  "sub": "Chinese",
  "city": "Tangerang",
  "address": "Summarecon Mall Serpong, Lantai 2, Food Temptation, Jl. Boulevard Gading Serpong, Serpong Utara, Tangerang",
  "rating": 4.1,
  "count": 82,
  "km": 38.0,
  "days": 5
 },
 {
  "id": 64,
  "code": "JBD-00042",
  "name": "Hiroya Japanese Restaurant",
  "type": "Restoran",
  "sub": "Jepang",
  "city": "Depok",
  "address": "Universitas Indonesia, PSJ, Jl. Prof. Dr. Selo Soemardjan, Beji, Depok",
  "rating": 4.1,
  "count": 20,
  "km": 31.7,
  "days": 4
 },
 {
  "id": 65,
  "code": "JBD-00048",
  "name": "YamMie Hotplate",
  "type": "Restoran",
  "sub": "Bakmi",
  "city": "Depok",
  "address": "Margo City, Lantai 2, Food Court, Jl. Margonda Raya, Beji, Depok",
  "rating": 4,
  "count": 85,
  "km": 26.2,
  "days": 26
 },
 {
  "id": 66,
  "code": "JBD-00022",
  "name": "Foresthree",
  "type": "Restoran",
  "sub": "Café",
  "city": "Bogor",
  "address": "Jl. H. Achmad Adnawijaya, Bogor Utara, Bogor",
  "rating": 4.2,
  "count": 65,
  "km": 52.5,
  "days": 15
 },
 {
  "id": 67,
  "code": "JBD-00023",
  "name": "Giuliani Ristorante e Pizza",
  "type": "Restoran",
  "sub": "Itali",
  "city": "Bogor",
  "address": "Taman Budaya Sentul, Jl. Siliwangi No. 1, Sentul, Bogor",
  "rating": 4.3,
  "count": 147,
  "km": 49.0,
  "days": 3
 },
 {
  "id": 68,
  "code": "JBD-00017",
  "name": "Tsamara Resto & Function Hall",
  "type": "Restoran",
  "sub": "Casual Dining",
  "city": "Bekasi",
  "address": "Jl. Raya Hankam No. 69, Pondok Melati, Bekasi",
  "rating": 4.1,
  "count": 150,
  "km": 21.6,
  "days": 8
 }
];
var SEED_VOTES = {"1":{"q0":[80,4,0],"q1":[78,5,1],"q2":[70,10,2],"q3":[40,35,6],"q4":[60,10,2],"q5":[45,30,5],"q6":[50,20,5],"q7":[60,15,2]},"2":{"q0":[120,8,1],"q1":[110,15,2],"q2":[118,10,1],"q3":[95,30,5],"q4":[60,40,8],"q6":[70,30,3]},"3":{"q0":[24,2,0],"q1":[22,3,0],"q2":[20,4,1],"q3":[18,5,1],"q4":[4,6,12],"q6":[15,5,2]},"4":{"q0":[20,12,2],"q1":[30,5,1],"q2":[15,15,6],"q3":[10,14,10],"q5":[25,9,2]},"5":{"q0":[4,4,2],"q1":[8,2,0],"q3":[1,2,7],"q4":[8,1,1]},"6":{"q0":[6,2,0],"q2":[1,1,5],"q4":[3,3,2]},"7":{"q0":[0,1,3],"q4":[2,1,1]},"8":{"q7":[77,35,15],"q0":[25,8,6],"q6":[61,32,18],"q4":[58,21,11]},"9":{"q5":[44,28,11],"q6":[43,18,10]},"10":{"q4":[11,8,3],"q2":[13,9,6],"q0":[21,14,13],"q3":[16,14,5],"q6":[27,19,19],"q7":[11,6,6]},"11":{"q7":[45,9,5],"q4":[17,7,5],"q1":[23,7,3],"q3":[12,4,2],"q5":[40,12,10]},"12":{"q4":[4,3,2],"q0":[6,5,2],"q2":[5,5,2],"q3":[5,3,2],"q1":[7,4,4],"q7":[6,3,3],"q5":[7,5,4],"q6":[7,4,2]},"13":{"q2":[17,6,3],"q4":[13,3,3],"q0":[8,3,2],"q1":[32,10,10],"q3":[39,10,4],"q5":[9,4,2],"q6":[38,9,5]},"14":{"q4":[21,4,2],"q5":[29,8,4],"q1":[34,12,7],"q6":[20,4,2],"q0":[13,5,3],"q2":[37,11,8],"q7":[64,15,12],"q3":[60,18,14]},"15":{"q2":[29,5,3],"q0":[11,1,1],"q5":[7,2,1],"q3":[27,7,2],"q7":[21,2,1],"q4":[10,2,1],"q6":[11,1,0]},"16":{"q1":[38,5,5],"q4":[97,17,7]},"17":{"q7":[2,1,0],"q5":[2,1,0],"q1":[7,3,1],"q4":[11,2,1],"q6":[5,2,1]},"18":{"q5":[63,55,35],"q3":[32,29,19],"q6":[37,43,22],"q7":[57,47,40],"q4":[23,19,9],"q1":[39,32,22],"q2":[26,24,13],"q0":[34,41,16]},"19":{"q4":[6,6,4],"q2":[17,20,14],"q3":[15,16,11],"q5":[16,22,12],"q0":[8,9,8],"q6":[12,10,7],"q1":[21,24,13]},"20":{"q6":[61,15,7],"q4":[62,12,11],"q7":[32,9,3]},"21":{"q5":[56,30,12],"q1":[81,29,17],"q4":[25,10,6],"q2":[26,10,7],"q6":[28,16,6],"q7":[63,30,19],"q0":[79,24,21],"q3":[29,13,13]},"22":{"q5":[3,2,1],"q3":[7,4,1],"q0":[6,3,1],"q1":[3,2,1],"q7":[7,3,3],"q4":[7,3,3],"q2":[7,6,2]},"23":{"q5":[33,8,6],"q7":[27,11,10],"q1":[42,22,12],"q4":[21,12,4]},"24":{"q4":[5,2,2],"q1":[15,10,3],"q0":[13,8,3],"q2":[15,9,7]},"25":{"q7":[18,1,1],"q1":[13,3,2],"q0":[20,1,1],"q5":[13,3,1],"q3":[12,1,1]},"26":{"q1":[8,9,3],"q7":[26,21,10],"q0":[32,19,9],"q2":[30,25,10]},"27":{"q1":[11,1,0],"q6":[5,1,0],"q4":[16,1,0],"q0":[20,1,1],"q2":[16,1,0],"q5":[16,1,0],"q3":[16,2,1],"q7":[6,1,0]},"28":{"q6":[8,7,3],"q3":[10,5,4],"q2":[10,5,4],"q7":[2,1,1],"q0":[7,4,2],"q1":[6,3,3],"q5":[5,6,2]},"29":{"q1":[16,6,2],"q3":[10,2,1],"q7":[26,6,6]},"30":{"q5":[19,4,3],"q6":[84,13,11],"q4":[55,12,7]},"31":{"q0":[43,29,14],"q4":[44,27,24],"q2":[31,28,15],"q1":[37,23,19],"q6":[45,47,21],"q5":[16,14,5],"q3":[23,17,6],"q7":[31,25,11]},"32":{"q3":[3,1,1],"q5":[9,2,2],"q6":[8,1,1],"q4":[7,2,1]},"33":{"q3":[8,9,3],"q1":[18,12,5],"q6":[23,18,11],"q2":[21,13,13],"q0":[23,20,14]},"34":{"q4":[43,10,6],"q5":[35,5,2],"q6":[20,2,1],"q0":[13,2,1],"q7":[28,3,3],"q3":[22,7,3]},"35":{"q7":[65,2,1],"q5":[30,5,4],"q4":[52,5,4],"q6":[36,4,2]},"36":{"q7":[23,1,1],"q5":[19,2,1],"q4":[45,4,3],"q3":[54,2,1],"q0":[38,1,1]},"37":{"q2":[8,1,0],"q1":[23,1,0],"q0":[16,1,0],"q6":[9,1,0]},"38":{"q5":[36,12,10],"q7":[37,7,7],"q6":[21,5,2],"q2":[45,12,10]},"39":{"q5":[114,7,6],"q4":[128,15,9],"q1":[31,4,3],"q7":[50,4,3],"q0":[34,8,5],"q2":[77,14,8],"q3":[107,10,5]},"40":{"q3":[12,4,2],"q2":[8,4,2],"q5":[11,4,2]},"41":{"q0":[29,8,5],"q4":[63,11,9],"q2":[43,12,5],"q6":[38,5,5],"q5":[31,7,3],"q7":[59,16,7]},"42":{"q6":[35,7,4],"q4":[31,10,9],"q3":[22,4,1],"q0":[13,3,2],"q5":[27,9,4],"q1":[13,5,3],"q2":[24,4,3],"q7":[19,4,2]},"43":{"q1":[12,1,0],"q4":[4,1,0],"q0":[12,1,0],"q7":[8,0,0],"q6":[11,1,1],"q5":[13,1,0]},"44":{"q2":[19,24,10],"q1":[9,8,7],"q7":[11,8,5],"q4":[30,29,20],"q3":[35,21,16],"q0":[16,18,8],"q5":[27,25,11]},"45":{"q7":[26,10,5],"q4":[10,2,1],"q2":[20,4,2]},"46":{"q0":[13,8,5],"q4":[33,17,7],"q7":[16,8,3],"q5":[14,8,4],"q1":[33,14,9],"q2":[20,8,8],"q3":[25,10,6],"q6":[25,20,7]},"47":{"q5":[29,13,7],"q3":[41,26,13],"q4":[47,22,16],"q0":[42,24,9],"q6":[11,5,5],"q7":[41,22,14]},"48":{"q2":[8,3,2],"q1":[14,7,5],"q6":[5,3,2],"q4":[10,4,3],"q3":[15,5,3],"q0":[15,10,7],"q5":[5,3,2],"q7":[10,6,5]},"49":{"q3":[12,1,1],"q6":[4,1,0],"q4":[2,1,0]},"50":{"q0":[3,1,0],"q5":[1,1,0],"q2":[3,1,0],"q7":[1,1,0],"q4":[3,1,0],"q1":[3,1,0]},"51":{"q6":[2,2,2],"q0":[6,6,5],"q4":[7,7,4],"q5":[10,7,6]},"52":{"q2":[32,14,8],"q4":[13,11,4],"q6":[39,19,17],"q7":[24,9,5],"q5":[21,9,4],"q3":[10,8,3]},"53":{"q6":[41,15,7],"q1":[43,16,6],"q4":[45,15,12],"q7":[30,15,5],"q2":[40,12,6]},"54":{"q7":[4,1,0],"q3":[6,2,2],"q0":[9,1,1],"q1":[8,3,1],"q4":[5,2,1],"q6":[12,4,2],"q5":[20,2,1],"q2":[18,3,2]},"55":{"q6":[8,8,3],"q3":[12,8,6],"q5":[18,14,8],"q1":[20,12,9],"q4":[22,10,9],"q7":[23,13,9],"q2":[19,16,11],"q0":[12,12,6]},"56":{"q3":[8,9,3],"q7":[6,6,3],"q5":[3,3,2]},"57":{"q5":[21,16,10],"q3":[11,10,7],"q7":[8,8,5],"q6":[22,22,10]},"58":{"q1":[9,3,2],"q6":[21,5,3],"q2":[19,4,1],"q5":[14,4,2],"q7":[23,5,2],"q4":[8,1,1],"q0":[9,3,2],"q3":[11,4,2]},"59":{"q2":[13,4,4],"q4":[26,8,6],"q5":[31,8,4],"q6":[36,6,3],"q3":[17,5,3],"q7":[39,7,3]},"60":{"q1":[35,29,27],"q6":[7,8,8],"q4":[13,20,7],"q0":[23,37,18],"q2":[17,16,16],"q3":[8,11,7],"q5":[19,22,8],"q7":[28,30,24]},"61":{"q1":[4,3,3],"q0":[9,9,6],"q4":[5,4,2],"q7":[14,10,9]},"62":{"q5":[14,16,11],"q6":[9,13,10],"q3":[6,9,4]},"63":{"q4":[26,17,14],"q3":[18,17,7],"q7":[22,16,16],"q0":[17,15,9],"q1":[9,9,8]},"64":{"q2":[6,1,1],"q6":[3,0,0],"q4":[12,1,1],"q7":[9,1,1],"q3":[7,1,0]},"65":{"q7":[16,18,9],"q2":[18,20,9],"q1":[9,7,6],"q3":[13,13,8],"q4":[21,20,7],"q0":[9,11,9],"q5":[21,20,11],"q6":[12,12,11]},"66":{"q0":[27,11,4],"q6":[13,8,5],"q7":[13,6,3],"q1":[11,4,3],"q3":[15,6,4],"q5":[15,8,6]},"67":{"q2":[26,4,3],"q6":[41,12,6],"q1":[67,9,5],"q4":[52,12,7]},"68":{"q2":[69,18,13],"q1":[51,17,7],"q3":[15,4,3],"q0":[57,26,16],"q6":[42,16,10],"q5":[22,7,5],"q7":[70,18,17],"q4":[19,6,2]}};
