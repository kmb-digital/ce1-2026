/**
 * ANALISA PENILAIAN PENSYARAH — KMB
 * Backend Google Apps Script (Unit Digitalisasi KMB)
 *
 * Simpan data dalam Google Sheet (tab STAF, PENILAIAN, TETAPAN, LOG)
 * dan fail Excel yang dimuat naik dalam folder Google Drive.
 *
 * Langkah pertama: jalankan fungsi setup() sekali dari editor.
 */

// Biarkan kosong jika skrip ini dibuka dari Sheet (Extensions > Apps Script).
// Jika skrip berasingan, letak ID Google Sheet di sini.
const SS_ID = '';

// ── Sambungan ke Sistem Peperiksaan KMB (log masuk dikongsi) ──
// Isi ID Google Sheet sistem exam (bahagian antara /d/ dan /edit dalam URL Sheet).
// Biarkan kosong untuk guna akaun tempatan (tab STAF + nombor gaji).
const EXAM_SHEET_ID = '';
const EXAM_TAB = 'PENGGUNA';
const FOLDER_NAME = 'Analisa Penilaian Pensyarah - Fail Excel';
const N_ITEM = 30;
const TOKEN_TTL = 21600; // 6 jam
const APP_URL = 'https://kmb-digital.github.io/ce1-2026/';

// Senarai subjek lalai (tanpa SL/HL). Admin boleh ubah di halaman Pentadbiran → Tetapan.
const SUBJEK_LALAI = [
  'MALAY', 'ENGLISH B', 'BIOLOGY', 'CHEMISTRY', 'PHYSICS',
  'MATHEMATICS: ANALYSIS & APPROACHES', 'MATHEMATICS: APPLICATIONS & INTERPRETATION',
  'ECONOMICS', 'BUSINESS MANAGEMENT', 'DIGITAL SOCIETY', 'ENVIRONMENTAL SYSTEMS & SOCIETIES',
  'THEORY OF KNOWLEDGE', 'PENDIDIKAN ISLAM',
  'ENGLISH I', 'MATHEMATICS I', 'ICT ESSENTIALS', 'BASIC THINKING SKILLS',
  'STRUCTURE ALGORITHM & COMPUTER PROBLEM SOLVING', 'CHEMISTRY I', 'PHYSICS I',
  'PENGHAYATAN ISLAM I', 'PENDIDIKAN MORAL I'
];

const COLS = {
  STAF: ['emel', 'nama', 'jabatan', 'no_gaji', 'peranan', 'subjek', 'nama_lain', 'aktif', 'salt', 'hash', 'mesti_tukar', 'unit'],
  PENILAIAN: ['id', 'sesi', 'ce', 'masa', 'sumber', 'jabatan', 'pensyarah', 'kelas']
    .concat(Array.from({ length: N_ITEM }, (_, i) => 's' + (i + 1)))
    .concat(['amalan', 'penambahbaikan', 'penilai', 'jawatan_penilai', 'emel_penilai', 'ref', 'subjek', 'diedit']),
  TETAPAN: ['kunci', 'nilai'],
  PERMOHONAN: ['id', 'masa', 'eval_id', 'emel_penilai', 'penilai', 'pensyarah', 'kelas', 'sesi_ce', 'sebab', 'status', 'masa_keputusan', 'catatan', 'oleh'],
  LOG: ['masa', 'emel', 'tindakan', 'butiran'],
  // Salinan senarai staf bagi setiap tahun yang telah ditutup (tiada no_gaji / kata laluan)
  STAF_ARKIB: ['tahun', 'emel', 'nama', 'jabatan', 'unit', 'subjek', 'nama_lain', 'masa_simpan']
};

/* ================= SETUP ================= */
function setup() {
  const book = ss_();
  Object.keys(COLS).forEach(name => {
    let sh = book.getSheetByName(name);
    if (!sh) sh = book.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else header_(sh, name);
  });
  const t = book.getSheetByName('TETAPAN');
  if (t.getLastRow() < 2) {
    t.getRange(2, 1, 4, 2).setValues([['sesi', 'JUN-DIS 2026'], ['ce', 'CE-1'], ['borang_buka', 'YA'], ['admin_emel', '']]);
  }
  if (!readTable_('TETAPAN').some(r => r.kunci === 'superadmin_emel')) append_('TETAPAN', [{ kunci: 'superadmin_emel', nilai: '' }]);
  if (!readTable_('TETAPAN').some(r => r.kunci === 'admin_emel')) append_('TETAPAN', [{ kunci: 'admin_emel', nilai: '' }]);
  // no_gaji disimpan sebagai teks supaya sifar di depan tidak hilang
  book.getSheetByName('STAF').getRange('D:D').setNumberFormat('@');
  folder_();
  return 'Setup selesai. Tambah diri anda dalam tab STAF dengan peranan ADMIN.';
}

/* ================= ENTRY POINTS ================= */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Analisa Penilaian Pensyarah KMB')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function doPost(e) {
  let out;
  try { out = handle_(JSON.parse(e.postData.contents)); }
  catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Dipanggil oleh google.script.run bila halaman dihidang terus oleh Apps Script
function api(req) {
  try { return handle_(req); }
  catch (err) { return { ok: false, error: String(err && err.message || err) }; }
}

function handle_(req) {
  const a = req.action;
  if (a === 'login') return login_(req);
  if (a === 'info') { const c = cfg_(); return { ok: true, mode: examMode_() ? 'exam' : 'local', ce: c.ce, jenis: c.jenis }; }
  const user = auth_(req.token);
  if (!user) return { ok: false, error: 'SESI_TAMAT' };
  switch (a) {
    case 'changePass': return changePass_(user, req);
    case 'logout': CacheService.getScriptCache().remove('t_' + req.token); return { ok: true };
    case 'me': return me_(user);
    case 'submitEval': return submitEval_(user, req.data, req.editId);
    case 'requestEdit': return requestEdit_(user, req.id, req.sebab);
  }
  // Tindakan di bawah hanya untuk SUPER ADMIN. ADMIN biasa = lihat sahaja.
  if (user.peranan !== 'SUPERADMIN') return { ok: false, error: 'Tiada kebenaran. Hanya Super Admin boleh membuat perubahan.' };
  switch (a) {
    case 'importRows': return importRows_(user, req);
    case 'listStaf': return listStaf_();
    case 'examStaf': return examStaf_();
    case 'saveStaf': return saveStaf_(user, req.rows);
    case 'resetPass': return resetPass_(user, req.emel);
    case 'deleteEval': return deleteEval_(user, req.id, true);
    case 'setCfg': return setCfg_(user, req.cfg);
    case 'setPeta': return setPeta_(user, req.peta);
    case 'decideReq': return decideReq_(user, req.id, req.lulus, req.catatan);
    case 'mulaTahun': return mulaTahun_(user, req);
  }
  return { ok: false, error: 'Tindakan tidak dikenali.' };
}

/* ================= AKAUN SISTEM PEPERIKSAAN (log masuk dikongsi) =================
 * Jika EXAM_SHEET_ID diisi, guru log masuk dengan emel + kata laluan Sistem Peperiksaan KMB.
 * Peranan KETUA_JABATAN → KJ, KETUA_UNIT → KU, lain-lain → GURU.
 * Admin sistem CE = emel dalam tab TETAPAN, kunci "admin_emel" (pisahkan dengan ;).
 * Script Properties: EXAM_PEPPER = nilai PEPPER daripada projek Portal Staf sistem exam.
 */
function examMode_() { return !!EXAM_SHEET_ID; }
function examTbl_() {
  const sh = SpreadsheetApp.openById(EXAM_SHEET_ID).getSheetByName(EXAM_TAB);
  if (!sh) throw new Error('Tab ' + EXAM_TAB + ' tidak dijumpai dalam Sheet sistem exam.');
  const v = sh.getDataRange().getValues();
  const h = v[0].map(x => String(x).trim());
  const rows = v.slice(1).map((r, i) => { const o = { _row: i + 2 }; h.forEach((k, j) => o[k] = r[j]); return o; })
    .filter(o => String(o.ID_LOGIN || '').trim());
  return { sh: sh, h: h, rows: rows };
}
function examRow_(emel) {
  return examTbl_().rows.find(x => String(x.ID_LOGIN).trim().toLowerCase() === emel) || null;
}
function examPepper_() {
  const p = PropertiesService.getScriptProperties().getProperty('EXAM_PEPPER');
  if (!p) throw new Error('EXAM_PEPPER belum ditetapkan dalam Script Properties projek CE.');
  return p;
}
function examSha_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, examPepper_() + '|' + s, Utilities.Charset.UTF_8));
}
function examCheck_(pw, h) {
  h = String(h || '');
  const i = h.indexOf('$');
  if (i < 1) return false;
  return examSha_(h.slice(0, i) + pw) === h.slice(i + 1);
}
function examMake_(pw) { const salt = Utilities.getUuid().slice(0, 8); return salt + '$' + examSha_(salt + pw); }
function examRoles_(r) { return String(r.PERANAN || '').split(',').map(s => s.trim().toUpperCase()).filter(Boolean); }
// Super Admin = semua kuasa (tetapan, import, staf, padam, permohonan edit).
// Admin = lihat semua laporan sahaja, tiada perubahan.
// TETAPAN: superadmin_emel dan admin_emel (pisahkan dengan ;). STAF: peranan SUPERADMIN / ADMIN juga diterima.
function roleLists_() {
  const o = {};
  readTable_('TETAPAN').forEach(r => o[r.kunci] = r.nilai);
  const sp = x => String(x || '').toLowerCase().split(/[;,\s]+/).filter(Boolean);
  return { sup: sp(o.superadmin_emel), adm: sp(o.admin_emel) };
}
function admins_() { const L = roleLists_(); return L.sup.concat(L.adm); }
function superEmails_() {
  const L = roleLists_();
  const st = readStaf_().filter(s => s.aktif && s.peranan === 'SUPERADMIN' && s.emel).map(s => s.emel);
  const all = L.sup.concat(st);
  return all.length ? all : L.adm.concat(readStaf_().filter(s => s.aktif && s.peranan === 'ADMIN' && s.emel).map(s => s.emel));
}
function resolveRole_(emel, base) {
  const L = roleLists_();
  let r = base;
  if (L.sup.indexOf(emel) >= 0) r = 'SUPERADMIN';
  else if (L.adm.indexOf(emel) >= 0 && r !== 'SUPERADMIN') r = 'ADMIN';
  // Serasi dengan tetapan lama: jika belum ada Super Admin langsung, Admin bertindak sebagai Super Admin
  if (r === 'ADMIN' && !L.sup.length && !readStaf_().some(s => s.aktif && s.peranan === 'SUPERADMIN')) r = 'SUPERADMIN';
  return r;
}
// Gabung akaun exam (identiti, peranan, kata laluan) dengan tab STAF CE (jabatan, unit, subjek, ejaan nama)
function userFromExam_(emel, r) {
  const ce = readStaf_().find(s => s.emel === emel && s.aktif) || null;
  const roles = examRoles_(r);
  const base = (ce && (ce.peranan === 'SUPERADMIN' || ce.peranan === 'ADMIN')) ? ce.peranan : roles.indexOf('KETUA_JABATAN') >= 0 ? 'KJ' : roles.indexOf('KETUA_UNIT') >= 0 ? 'KU' : 'GURU';
  const peranan = resolveRole_(emel, base);
  return {
    emel: emel, nama: ce ? ce.nama : norm_(r.NAMA).toUpperCase(),
    jabatan: (ce && ce.jabatan) || jab_(r.JABATAN), unit: (ce && ce.unit) || norm_(r.UNIT).toUpperCase(),
    peranan: peranan, mustChange: String(r.PERLU_TUKAR).trim().toUpperCase() === 'YA', dalamStaf: !!ce, nama_lain: ce ? ce.nama_lain : ''
  };
}

/* ================= AUTH ================= */
function login_(req) {
  const emel = norm_(req.emel).toLowerCase();
  const pass = String(req.pass || '').trim();
  if (!emel || !pass) return { ok: false, error: 'Isi emel dan kata laluan.' };
  const cache = CacheService.getScriptCache();
  const tries = Number(cache.get('try_' + emel) || 0);
  if (tries >= 5) return { ok: false, error: 'Terlalu banyak cubaan. Cuba lagi selepas 10 minit.' };
  let good = false, mustChange = false;
  if (examMode_()) {
    const r = examRow_(emel);
    if (r && String(r.AKTIF).trim().toUpperCase() !== 'TIDAK' && examCheck_(pass, r.HASH)) {
      good = true;
      mustChange = String(r.PERLU_TUKAR).trim().toUpperCase() === 'YA';
      if (mustChange && r.TARIKH_KL_AWAL instanceof Date && (new Date() - r.TARIKH_KL_AWAL) > 14 * 86400000) {
        return { ok: false, error: 'Kata laluan awal anda telah tamat tempoh. Hubungi Unit Peperiksaan & Pentaksiran (UPPD) untuk set semula.' };
      }
    }
  } else {
    const s = readStaf_().find(x => x.emel === emel && x.aktif);
    if (s) {
      good = s.hash ? hash_(s.salt, pass) === s.hash : (!!s.no_gaji && pass === s.no_gaji);
      mustChange = !s.hash || s.mesti_tukar;
    }
  }
  if (!good) {
    cache.put('try_' + emel, String(tries + 1), 600);
    return { ok: false, error: 'Emel atau kata laluan salah.' };
  }
  cache.remove('try_' + emel);
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache.put('t_' + token, emel, TOKEN_TTL);
  log_(emel, 'login', '');
  return { ok: true, token: token, mustChange: mustChange };
}

function auth_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const emel = cache.get('t_' + token);
  if (!emel) return null;
  let user = null;
  if (examMode_()) {
    const r = examRow_(emel);
    if (r && String(r.AKTIF).trim().toUpperCase() !== 'TIDAK') user = userFromExam_(emel, r);
  } else {
    const s = readStaf_().find(x => x.emel === emel && x.aktif);
    if (s) { user = s; user.mustChange = !s.hash || s.mesti_tukar; user.peranan = resolveRole_(emel, s.peranan); }
  }
  if (!user) return null;
  cache.put('t_' + token, emel, TOKEN_TTL);
  return user;
}

function changePass_(user, req) {
  const oldP = String(req.old || '').trim(), newP = String(req.pass || '').trim();
  if (newP.length < 8) return { ok: false, error: 'Kata laluan baharu mesti sekurang-kurangnya 8 aksara.' };
  if (!/[A-Za-z]/.test(newP) || !/[0-9]/.test(newP)) return { ok: false, error: 'Kata laluan baharu mesti mengandungi huruf dan nombor.' };
  if (newP === oldP) return { ok: false, error: 'Kata laluan baharu mesti berbeza daripada yang lama.' };
  if (examMode_()) {
    return withLock_(() => {
      const t = examTbl_();
      const r = t.rows.find(x => String(x.ID_LOGIN).trim().toLowerCase() === user.emel);
      if (!r || !examCheck_(oldP, r.HASH)) return { ok: false, error: 'Kata laluan semasa salah.' };
      const set = (k, v) => { const c = t.h.indexOf(k); if (c >= 0) t.sh.getRange(r._row, c + 1).setValue(v); };
      set('HASH', examMake_(newP)); set('PERLU_TUKAR', 'TIDAK'); set('TARIKH_KL_AWAL', '');
      log_(user.emel, 'tukar kata laluan (akaun exam)', '');
      return { ok: true };
    });
  }
  const okOld = user.hash ? hash_(user.salt, oldP) === user.hash : oldP === user.no_gaji;
  if (!okOld) return { ok: false, error: 'Kata laluan semasa salah.' };
  if (newP === user.no_gaji) return { ok: false, error: 'Kata laluan baharu tidak boleh sama dengan nombor gaji.' };
  const salt = Utilities.getUuid();
  updateStaf_(user.emel, { salt: salt, hash: hash_(salt, newP), mesti_tukar: 'TIDAK' });
  log_(user.emel, 'tukar kata laluan', '');
  return { ok: true };
}

function resetPass_(admin, emel) {
  if (examMode_()) return { ok: false, error: 'Akaun dikongsi dengan Sistem Peperiksaan. Set semula kata laluan dibuat oleh UPPD dalam Sistem Peperiksaan.' };
  updateStaf_(String(emel).toLowerCase(), { salt: '', hash: '', mesti_tukar: 'YA' });
  log_(admin.emel, 'reset kata laluan', emel);
  return { ok: true };
}

function hash_(salt, pass) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(d);
}

/* ===== Seragamkan nama jabatan =====
 * TETAPAN kunci "peta_jabatan" = NAMA LAMA=>NAMA BAHARU; ... Digunakan setiap kali data dibaca dan diimport,
 * jadi data asal tidak diubah dan Excel lama/baharu terus ikut nama yang seragam. */
let PETA_ = null;
function peta_() {
  if (PETA_) return PETA_;
  const o = {};
  readTable_('TETAPAN').forEach(r => { if (r.kunci === 'peta_jabatan') String(r.nilai || '').split(';').forEach(x => {
    const p = x.split('=>'); if (p.length === 2 && norm_(p[0]) && norm_(p[1])) o[norm_(p[0]).toUpperCase()] = norm_(p[1]).toUpperCase();
  }); });
  PETA_ = o;
  return o;
}
function jab_(v) { const k = norm_(v).toUpperCase(); return peta_()[k] || k; }
function jabRaw_() {
  const c = {};
  const add = (v, k) => { v = norm_(v).toUpperCase(); if (!v) return; c[v] = c[v] || { staf: 0, nilai: 0 }; c[v][k]++; };
  readTable_('STAF').forEach(r => add(r.jabatan, 'staf'));
  readTable_('PENILAIAN').forEach(r => add(r.jabatan, 'nilai'));
  return Object.keys(c).sort().map(k => ({ nama: k, staf: c[k].staf, nilai: c[k].nilai }));
}
function setPeta_(admin, peta) {
  const parts = Object.keys(peta || {}).map(k => [norm_(k).toUpperCase(), norm_(peta[k]).toUpperCase()]).filter(p => p[0] && p[1] && p[0] !== p[1]);
  const val = parts.map(p => p[0] + '=>' + p[1]).join(';');
  withLock_(() => {
    const sh = sheet_('TETAPAN');
    const vals = sh.getDataRange().getValues();
    const r = vals.findIndex(v => v[0] === 'peta_jabatan');
    if (r < 0) vals.push(['peta_jabatan', val]); else vals[r][1] = val;
    sh.clearContents();
    sh.getRange(1, 1, vals.length, 2).setValues(vals);
  });
  PETA_ = null;
  log_(admin.emel, 'peta jabatan', val);
  return Object.assign({ ok: true }, listStaf_());
}

function listStaf_() {
  const staf = readStaf_().map(s => strip_(s));
  if (examMode_()) {
    const ex = {};
    examTbl_().rows.forEach(r => ex[String(r.ID_LOGIN).trim().toLowerCase()] = r);
    staf.forEach(s => {
      const r = s.emel && ex[s.emel];
      s.examPeranan = r ? examRoles_(r).join(', ') : '';
      s.examAda = !!r;
      delete s.no_gaji;
    });
  }
  return { ok: true, staf: staf, mode: examMode_() ? 'exam' : 'local', admins: admins_(), jabRaw: jabRaw_(), peta: peta_() };
}

function examStaf_() {
  if (!examMode_()) return { ok: false, error: 'Sistem belum disambung ke Sistem Peperiksaan.' };
  return {
    ok: true, staf: examTbl_().rows.filter(r => String(r.AKTIF).trim().toUpperCase() !== 'TIDAK').map(r => ({
      emel: String(r.ID_LOGIN).trim().toLowerCase(), nama: norm_(r.NAMA).toUpperCase(),
      peranan: examRoles_(r).join(', '), unit: norm_(r.UNIT).toUpperCase(), jabatan: norm_(r.JABATAN).toUpperCase()
    }))
  };
}

/* ================= DATA FOR USER ================= */
function me_(user) {
  const cfg = cfg_();
  const staf = readStaf_().filter(s => s.aktif);
  const canon = canonMap_(staf);
  const all = readEvals_().map(e => { e.pensyarah = canon[e.pensyarah] || e.pensyarah; return e; });
  const role = user.peranan;
  // Peranan: ADMIN = semua; KJ = semua dalam jabatannya; KU = semua dalam unitnya; GURU = diri sendiri
  const jabOf = {}, unitOf = {};
  staf.forEach(s => { jabOf[s.nama] = s.jabatan; unitOf[s.nama] = s.unit; });
  const isAdm = role === 'ADMIN' || role === 'SUPERADMIN';
  const visible = all.filter(e =>
    isAdm ||
    e.pensyarah === user.nama ||
    (role === 'KJ' && (jabOf[e.pensyarah] || e.jabatan) === user.jabatan) ||
    (role === 'KU' && !!user.unit && unitOf[e.pensyarah] === user.unit));
  // Penilaian yang dibuat oleh pengguna ini: dalam sistem, atau melalui Microsoft Forms (Excel diimport) —
  // dipadankan dengan emel penilai, atau nama penilai (termasuk "nama lain" dalam senarai staf)
  const myNames = [user.nama].concat(String(user.nama_lain || '').split(/[;\n]/)).map(x => norm_(x).toUpperCase()).filter(Boolean);
  const given = all.filter(e => (e.emel_penilai && e.emel_penilai === user.emel) || (e.sumber === 'IMPORT' && myNames.indexOf(norm_(e.penilai).toUpperCase()) >= 0));
  const subj = {};
  staf.forEach(s => { if (s.subjek) subj[s.nama] = s.subjek; });
  const clean = e => { const o = Object.assign({}, e); if (!isAdm) delete o.emel_penilai; return o; };
  const reqs = readTable_('PERMOHONAN').map(r => ({ id: String(r.id), masa: r.masa instanceof Date ? r.masa.toISOString() : String(r.masa || ''),
    eval_id: String(r.eval_id), emel_penilai: String(r.emel_penilai || '').toLowerCase(), penilai: String(r.penilai || ''), pensyarah: String(r.pensyarah || ''),
    kelas: String(r.kelas || ''), sesi_ce: String(r.sesi_ce || ''), sebab: String(r.sebab || ''), status: String(r.status || ''),
    masa_keputusan: r.masa_keputusan instanceof Date ? r.masa_keputusan.toISOString() : String(r.masa_keputusan || ''), catatan: String(r.catatan || ''), oleh: String(r.oleh || '') }));
  return {
    ok: true,
    user: { emel: user.emel, nama: user.nama, jabatan: user.jabatan, unit: user.unit, peranan: role, mustChange: !!user.mustChange, dalamStaf: user.dalamStaf !== false },
    mode: examMode_() ? 'exam' : 'local',
    cfg: cfg,
    staf: staf.map(s => ({ nama: s.nama, jabatan: s.jabatan, unit: s.unit })),
    subj: subj,
    evals: visible.map(clean),
    arkib: arkibStaf_(),
    given: given.map(clean),
    reqs: role === 'SUPERADMIN' ? reqs : reqs.filter(r => r.emel_penilai === user.emel)
  };
}

/* ================= SUBMIT / DELETE ================= */
function submitEval_(user, d, editId) {
  const cfg = cfg_();
  d = d || {};
  let orig = null, req = null;
  if (editId) {
    orig = readEvals_().find(e => e.id === String(editId) && e.emel_penilai === user.emel);
    req = readTable_('PERMOHONAN').find(r => String(r.eval_id) === String(editId) && String(r.emel_penilai).toLowerCase() === user.emel && r.status === 'LULUS');
    if (!orig || !req) return { ok: false, error: 'Tiada kelulusan edit untuk penilaian ini.' };
    if (arkib_(orig.sesi, cfg)) return { ok: false, error: msgArkib_(orig.sesi) };
    d.pensyarah = orig.pensyarah;
  } else if (!cfg.buka) return { ok: false, error: 'Borang penilaian sedang ditutup.' };
  const staf = readStaf_().filter(s => s.aktif);
  const target = staf.find(s => s.nama === norm_(d.pensyarah).toUpperCase()) || (orig ? { nama: orig.pensyarah, jabatan: orig.jabatan } : null);
  if (!target) return { ok: false, error: 'Pensyarah tidak dijumpai dalam senarai staf.' };
  if (target.nama === user.nama) return { ok: false, error: 'Anda tidak boleh menilai diri sendiri.' };
  if (cfg.skipJab.indexOf(target.jabatan) >= 0) return { ok: false, error: 'Jabatan ' + target.jabatan + ' tidak dinilai.' };
  const sk = (d.sk || []).map(Number);
  if (sk.length !== N_ITEM || sk.some(x => !(x >= 1 && x <= 5))) return { ok: false, error: 'Sila isi skor 1–5 untuk semua 30 kriteria.' };
  if (!norm_(d.kelas)) return { ok: false, error: 'Sila isi kelas.' };
  if (!norm_(d.subjek)) return { ok: false, error: 'Sila pilih subjek.' };
  if (!norm_(d.jawatan)) return { ok: false, error: 'Sila pilih jawatan penilai.' };
  const row = {
    id: Utilities.getUuid(), sesi: cfg.sesi, ce: cfg.ce, masa: new Date().toISOString(), sumber: 'SISTEM',
    jabatan: target.jabatan, pensyarah: target.nama, kelas: norm_(d.kelas).toUpperCase(), subjek: norm_(d.subjek).toUpperCase(),
    amalan: String(d.amalan || '').trim().slice(0, 3000), penambahbaikan: String(d.pb || '').trim().slice(0, 3000),
    penilai: user.nama, jawatan_penilai: norm_(d.jawatan).toUpperCase(), emel_penilai: user.emel, ref: ''
  };
  sk.forEach((x, i) => row['s' + (i + 1)] = x);
  if (orig) {
    const patch = { kelas: row.kelas, subjek: row.subjek, amalan: row.amalan, penambahbaikan: row.penambahbaikan, jawatan_penilai: row.jawatan_penilai, diedit: new Date().toISOString() };
    sk.forEach((x, i) => patch['s' + (i + 1)] = x);
    withLock_(() => { patchRow_('PENILAIAN', orig.id, patch); patchRow_('PERMOHONAN', req.id, { status: 'SELESAI' }); });
    log_(user.emel, 'edit penilaian (diluluskan)', orig.pensyarah);
    return { ok: true, id: orig.id, edited: true };
  }
  withLock_(() => append_('PENILAIAN', [row]));
  log_(user.emel, 'hantar penilaian', target.nama);
  return { ok: true, id: row.id };
}

/* ================= PERMOHONAN EDIT ================= */
function requestEdit_(user, id, sebab) {
  sebab = String(sebab || '').trim();
  if (sebab.length < 5) return { ok: false, error: 'Sila nyatakan sebab permohonan edit.' };
  const e = readEvals_().find(x => x.id === String(id) && x.emel_penilai === user.emel);
  if (!e) return { ok: false, error: 'Penilaian tidak dijumpai.' };
  if (arkib_(e.sesi)) return { ok: false, error: msgArkib_(e.sesi) };
  if (e.sumber !== 'SISTEM') return { ok: false, error: 'Penilaian Microsoft Forms tidak boleh diedit dalam sistem. Hubungi Super Admin.' };
  const ada = readTable_('PERMOHONAN').find(r => String(r.eval_id) === e.id && (r.status === 'MENUNGGU' || r.status === 'LULUS'));
  if (ada) return { ok: false, error: ada.status === 'LULUS' ? 'Permohonan sudah diluluskan. Sila edit penilaian.' : 'Permohonan sedang menunggu keputusan.' };
  const row = { id: Utilities.getUuid(), masa: new Date().toISOString(), eval_id: e.id, emel_penilai: user.emel, penilai: user.nama,
    pensyarah: e.pensyarah, kelas: e.kelas, sesi_ce: e.sesi + ' ' + e.ce, sebab: sebab.slice(0, 1000), status: 'MENUNGGU', masa_keputusan: '', catatan: '', oleh: '' };
  withLock_(() => append_('PERMOHONAN', [row]));
  log_(user.emel, 'mohon edit', e.pensyarah);
  superEmails_().forEach(to => mail_(to, 'Permohonan edit penilaian: ' + user.nama,
    'Permohonan edit penilaian pensyarah baharu.\n\nPenilai: ' + user.nama + '\nPensyarah dinilai: ' + e.pensyarah + ' (' + e.kelas + ')\nSesi: ' + row.sesi_ce +
    '\nSebab: ' + sebab + '\n\nSemak dan buat keputusan di ' + APP_URL + ' (menu Permohonan Edit).'));
  return { ok: true };
}
function decideReq_(admin, id, lulus, catatan) {
  const r = readTable_('PERMOHONAN').find(x => String(x.id) === String(id));
  if (!r) return { ok: false, error: 'Permohonan tidak dijumpai.' };
  if (r.status !== 'MENUNGGU') return { ok: false, error: 'Permohonan ini sudah diputuskan.' };
  const ev = readEvals_().find(x => x.id === String(r.eval_id));
  if (lulus && ev && arkib_(ev.sesi)) return { ok: false, error: msgArkib_(ev.sesi) };
  const st = lulus ? 'LULUS' : 'DITOLAK';
  withLock_(() => patchRow_('PERMOHONAN', r.id, { status: st, masa_keputusan: new Date().toISOString(), catatan: String(catatan || '').slice(0, 500), oleh: admin.nama }));
  log_(admin.emel, 'keputusan permohonan ' + st, r.penilai + ' → ' + r.pensyarah);
  mail_(String(r.emel_penilai), 'Permohonan edit penilaian ' + (lulus ? 'DILULUSKAN' : 'DITOLAK'),
    'Permohonan anda untuk mengedit penilaian ' + r.pensyarah + ' (' + r.kelas + ') telah ' + (lulus ? 'DILULUSKAN' : 'DITOLAK') + '.' +
    (catatan ? '\nCatatan: ' + catatan : '') + (lulus ? '\n\nLog masuk ke ' + APP_URL + ', buka "Penilaian Saya Buat" dan tekan "Edit sekarang".' : ''));
  return { ok: true };
}
function patchRow_(name, id, patch) {
  const sh = sheet_(name);
  const h = header_(sh, name);
  const vals = sh.getDataRange().getValues();
  const ci = h.indexOf('id');
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][ci]) === String(id)) {
      Object.keys(patch).forEach(k => { const c = h.indexOf(k); if (c >= 0) sh.getRange(r + 1, c + 1).setValue(safe_(patch[k])); });
      return true;
    }
  }
  return false;
}
function mail_(to, subject, body) {
  try { if (to) GmailApp.sendEmail(to, subject, body, { name: 'Penilaian Pensyarah KMB' }); }
  catch (e) { log_('', 'emel gagal', to + ': ' + String(e && e.message || e)); }
}

function deleteEval_(user, id, isAdmin) {
  return withLock_(() => {
    const sh = sheet_('PENILAIAN');
    const vals = sh.getDataRange().getValues();
    const h = vals[0];
    const ci = h.indexOf('id'), ce = h.indexOf('emel_penilai'), cs = h.indexOf('sumber'), cse = h.indexOf('sesi');
    for (let r = 1; r < vals.length; r++) {
      if (String(vals[r][ci]) === String(id)) {
        if (arkib_(vals[r][cse])) return { ok: false, error: msgArkib_(vals[r][cse]) };
        if (!isAdmin) {
          if (String(vals[r][ce]).toLowerCase() !== user.emel || vals[r][cs] !== 'SISTEM') return { ok: false, error: 'Tiada kebenaran.' };
          if (!cfg_().buka) return { ok: false, error: 'Borang telah ditutup.' };
        }
        sh.deleteRow(r + 1);
        log_(user.emel, 'padam penilaian', id);
        return { ok: true };
      }
    }
    return { ok: false, error: 'Rekod tidak dijumpai.' };
  });
}

/* ================= ADMIN ================= */
function importRows_(user, req) {
  const sesi = norm_(req.sesi).toUpperCase(), ce = norm_(req.ce).toUpperCase();
  if (!sesi) return { ok: false, error: 'Sila isi sesi.' };
  const thn = cfg_().tahun;
  if (tahun_(sesi) !== thn) return { ok: false, error: 'Import hanya untuk tahun semasa (' + thn + '). Sesi mesti mengandungi tahun ' + thn + ', cth. JUN-DIS ' + thn + '.' };
  const rows = (req.rows || []).map(r => {
    const o = {
      id: Utilities.getUuid(), sesi: sesi, ce: ce, masa: r.masa || '', sumber: 'IMPORT',
      jabatan: jab_(r.jabatan), pensyarah: norm_(r.pensyarah).toUpperCase(), kelas: norm_(r.kelas).toUpperCase(),
      amalan: r.amalan || '', penambahbaikan: r.pb || '', penilai: norm_(r.penilai).toUpperCase(),
      jawatan_penilai: norm_(r.jawatan).toUpperCase(), emel_penilai: String(r.emel || '').toLowerCase(), ref: r.ref == null ? '' : String(r.ref)
    };
    for (let i = 0; i < N_ITEM; i++) o['s' + (i + 1)] = r.sk && r.sk[i] != null ? r.sk[i] : '';
    return o;
  });
  let fileUrl = '';
  if (req.fileB64) {
    const blob = Utilities.newBlob(Utilities.base64Decode(req.fileB64), MimeType.MICROSOFT_EXCEL, req.fileName || 'import.xlsx');
    const stamp = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyyMMdd_HHmm');
    blob.setName(stamp + '_' + (req.fileName || 'import.xlsx'));
    fileUrl = folder_().createFile(blob).getUrl();
  }
  const removed = withLock_(() => {
    // Ganti semua rekod IMPORT bagi sesi + CE yang sama. Rekod yang diisi dalam sistem kekal.
    const sh = sheet_('PENILAIAN');
    const vals = sh.getDataRange().getValues();
    const h = vals[0], cs = h.indexOf('sesi'), cc = h.indexOf('ce'), csu = h.indexOf('sumber');
    const keep = [h];
    let n = 0;
    for (let r = 1; r < vals.length; r++) {
      if (vals[r][csu] === 'IMPORT' && String(vals[r][cs]).toUpperCase() === sesi && String(vals[r][cc]).toUpperCase() === ce) { n++; continue; }
      keep.push(vals[r]);
    }
    sh.clearContents();
    sh.getRange(1, 1, keep.length, h.length).setValues(keep);
    append_('PENILAIAN', rows);
    return n;
  });
  log_(user.emel, 'import excel', (req.fileName || '') + ' · ' + rows.length + ' baris');
  return { ok: true, added: rows.length, removed: removed, fileUrl: fileUrl };
}

function saveStaf_(admin, rows) {
  return withLock_(() => {
    const sh = sheet_('STAF');
    header_(sh, 'STAF');
    const vals = sh.getDataRange().getValues();
    const h = vals[0];
    const byEmel = {};
    const byNama = {};
    for (let r = 1; r < vals.length; r++) {
      byEmel[String(vals[r][h.indexOf('emel')]).toLowerCase()] = r;
      byNama[norm_(vals[r][h.indexOf('nama')]).toUpperCase()] = r;
    }
    // Mod sistem exam: peranan & kata laluan datang dari Sistem Peperiksaan, jadi no_gaji/peranan tidak diubah di sini
    const editable = ['emel', 'nama', 'jabatan', 'subjek', 'nama_lain', 'aktif', 'unit'].concat(examMode_() ? [] : ['no_gaji', 'peranan']);
    const out = vals.slice();
    const delIdx = {};
    (rows || []).forEach(x => {
      if (x._padam) {
        const rd = (x._emelAsal && byEmel[String(x._emelAsal).toLowerCase()]) || (x._namaAsal && byNama[norm_(x._namaAsal).toUpperCase()]);
        if (rd != null) delIdx[rd] = true;
        return;
      }
      const o = {
        emel: String(x.emel || '').trim().toLowerCase(), nama: norm_(x.nama).toUpperCase(), jabatan: norm_(x.jabatan).toUpperCase(),
        no_gaji: String(x.no_gaji || '').trim(), peranan: ['SUPERADMIN', 'ADMIN', 'KJ', 'KU', 'GURU'].indexOf(String(x.peranan).toUpperCase()) >= 0 ? String(x.peranan).toUpperCase() : 'GURU',
        subjek: norm_(x.subjek).toUpperCase(), unit: norm_(x.unit).toUpperCase(), nama_lain: String(x.nama_lain || '').toUpperCase(), aktif: x.aktif === false || x.aktif === 'TIDAK' ? 'TIDAK' : 'YA'
      };
      if (!o.nama) return;
      let r = (x._emelAsal && byEmel[String(x._emelAsal).toLowerCase()]) || (o.emel && byEmel[o.emel]) || (x._namaAsal && byNama[norm_(x._namaAsal).toUpperCase()]) || byNama[o.nama];
      if (r == null) {
        const blank = h.map(() => '');
        blank[h.indexOf('mesti_tukar')] = 'YA';
        out.push(blank);
        r = out.length - 1;
      }
      editable.forEach(k => out[r][h.indexOf(k)] = safe_(o[k]));
    });
    const finalRows = out.filter((row, i) => !delIdx[i]);
    sh.clearContents();
    sh.getRange(1, 1, finalRows.length, h.length).setValues(finalRows);
    log_(admin.emel, 'kemas kini staf', String((rows || []).length));
    return listStaf_();
  });
}

function setCfg_(admin, c) {
  const map = { sesi: norm_(c.sesi).toUpperCase(), ce: norm_(c.ce).toUpperCase(), borang_buka: c.buka ? 'YA' : 'TIDAK' };
  const thn = cfg_().tahun;
  if (tahun_(map.sesi) !== thn) return { ok: false, error: 'Sesi aktif mesti dalam tahun ' + thn + ' (cth. JUN-DIS ' + thn + '). Untuk ke tahun baharu, guna butang "Mula tahun baharu".' };
  if (c.jenis != null) map.jenis_ce = norm_(c.jenis) || 'Pencerapan';
  if (Array.isArray(c.skipJab)) map.jabatan_tidak_dinilai = c.skipJab.map(x => norm_(x).toUpperCase()).filter(Boolean).join(';');
  if (Array.isArray(c.subjekList)) {
    const list = c.subjekList.map(x => norm_(x).toUpperCase()).filter(Boolean);
    map.senarai_subjek = list.filter((x, i) => list.indexOf(x) === i).join(';');
  }
  withLock_(() => {
    const sh = sheet_('TETAPAN');
    const vals = sh.getDataRange().getValues();
    Object.keys(map).forEach(k => {
      let r = vals.findIndex(v => v[0] === k);
      if (r < 0) { vals.push([k, map[k]]); } else vals[r][1] = map[k];
    });
    sh.clearContents();
    sh.getRange(1, 1, vals.length, 2).setValues(vals);
  });
  log_(admin.emel, 'tetapan', JSON.stringify(map));
  return { ok: true, cfg: cfg_() };
}

/* ================= HELPERS ================= */
function ss_() { return SS_ID ? SpreadsheetApp.openById(SS_ID) : SpreadsheetApp.getActive(); }
function sheet_(n) {
  let s = ss_().getSheetByName(n);
  if (!s && COLS[n]) { s = ss_().insertSheet(n); s.getRange(1, 1, 1, COLS[n].length).setValues([COLS[n]]); }
  if (!s) throw new Error('Tab ' + n + ' tiada. Jalankan setup().');
  return s;
}
function norm_(v) { return String(v == null ? '' : v).replace(/[ \s]+/g, ' ').trim(); }
// Elak teks ulasan dibaca sebagai formula oleh Google Sheets
function safe_(v) {
  if (v == null) return '';
  if (typeof v === 'string' && /^([=+@]|-\S)/.test(v)) return "'" + v;
  return v;
}
function yes_(v) { return v === true || /^(YA|YES|TRUE|Y|1)$/i.test(String(v).trim()); }

function readTable_(name) {
  const vals = sheet_(name).getDataRange().getValues();
  if (vals.length < 2) return [];
  const h = vals[0];
  return vals.slice(1).filter(r => r.some(c => c !== '')).map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i]); return o; });
}

function readStaf_() {
  return readTable_('STAF').map(s => ({
    emel: String(s.emel || '').trim().toLowerCase(), nama: norm_(s.nama).toUpperCase(), jabatan: jab_(s.jabatan),
    no_gaji: String(s.no_gaji == null ? '' : s.no_gaji).trim(), peranan: peranan_(s.peranan),
    subjek: norm_(s.subjek).toUpperCase(), unit: norm_(s.unit).toUpperCase(), nama_lain: String(s.nama_lain || ''), aktif: s.aktif === '' ? true : yes_(s.aktif),
    salt: String(s.salt || ''), hash: String(s.hash || ''), mesti_tukar: s.mesti_tukar === '' ? true : yes_(s.mesti_tukar)
  })).filter(s => s.nama);
}
// Terima juga kod Sistem Peperiksaan: KETUA_JABATAN → KJ, KETUA_UNIT → KU (boleh ada beberapa, dipisah koma)
function peranan_(v) {
  const L = String(v || '').toUpperCase().split(/[,;\/]+/).map(x => x.trim()).filter(Boolean);
  if (L.indexOf('SUPERADMIN') >= 0 || L.indexOf('SUPER ADMIN') >= 0) return 'SUPERADMIN';
  if (L.indexOf('ADMIN') >= 0) return 'ADMIN';
  if (L.indexOf('KJ') >= 0 || L.indexOf('KETUA_JABATAN') >= 0 || L.indexOf('KETUA JABATAN') >= 0) return 'KJ';
  if (L.indexOf('KU') >= 0 || L.indexOf('KETUA_UNIT') >= 0 || L.indexOf('KETUA UNIT') >= 0) return 'KU';
  return 'GURU';
}
function strip_(s) { const o = Object.assign({}, s); delete o.salt; delete o.hash; o.adaKataLaluan = !!s.hash; return o; }

function updateStaf_(emel, patch) {
  withLock_(() => {
    const sh = sheet_('STAF');
    const vals = sh.getDataRange().getValues();
    const h = vals[0], ce = h.indexOf('emel');
    for (let r = 1; r < vals.length; r++) {
      if (String(vals[r][ce]).trim().toLowerCase() === emel) {
        Object.keys(patch).forEach(k => sh.getRange(r + 1, h.indexOf(k) + 1).setValue(patch[k]));
        return;
      }
    }
  });
}

function canonMap_(staf) {
  const m = {};
  staf.forEach(s => String(s.nama_lain || '').split(/[;\n]/).map(x => norm_(x).toUpperCase()).filter(Boolean).forEach(a => m[a] = s.nama));
  return m;
}

function readEvals_() {
  return readTable_('PENILAIAN').map(r => {
    const sk = [];
    for (let i = 1; i <= N_ITEM; i++) { const n = Number(r['s' + i]); sk.push(r['s' + i] === '' || isNaN(n) ? null : n); }
    const m = r.masa instanceof Date ? r.masa.toISOString() : String(r.masa || '');
    return {
      id: String(r.id), sesi: String(r.sesi).toUpperCase(), ce: String(r.ce).toUpperCase(), masa: m, sumber: r.sumber,
      jabatan: jab_(r.jabatan), pensyarah: norm_(r.pensyarah).toUpperCase(), kelas: String(r.kelas || ''), sk: sk,
      amalan: String(r.amalan || ''), pb: String(r.penambahbaikan || ''), penilai: String(r.penilai || ''),
      jawatan: String(r.jawatan_penilai || ''), emel_penilai: String(r.emel_penilai || '').toLowerCase(), ref: String(r.ref || ''),
      subjek: norm_(r.subjek).toUpperCase(), diedit: r.diedit instanceof Date ? r.diedit.toISOString() : String(r.diedit || '')
    };
  });
}

// Pastikan baris tajuk ada semua kolum (untuk Sheet lama bila kolum baharu ditambah)
function header_(sh, name) {
  const n = sh.getLastColumn();
  const h = n ? sh.getRange(1, 1, 1, n).getValues()[0].map(String) : [];
  const missing = COLS[name].filter(k => h.indexOf(k) < 0);
  if (missing.length) {
    sh.getRange(1, h.length + 1, 1, missing.length).setValues([missing]);
    missing.forEach(k => h.push(k));
  }
  return h;
}

function append_(name, objs) {
  if (!objs.length) return;
  const sh = sheet_(name);
  const h = header_(sh, name);
  sh.getRange(sh.getLastRow() + 1, 1, objs.length, h.length).setValues(objs.map(o => h.map(k => safe_(o[k]))));
}

function cfg_() {
  const o = {};
  readTable_('TETAPAN').forEach(r => o[r.kunci] = r.nilai);
  const list = String(o.senarai_subjek || '').split(/[;\n]/).map(x => norm_(x).toUpperCase()).filter(Boolean);
  // Jabatan yang tidak dinilai (contoh: PENGURUSAN) — tidak keluar dalam borang dan Status Penilaian
  const skip = String(o.jabatan_tidak_dinilai == null ? 'PENGURUSAN' : o.jabatan_tidak_dinilai).split(/[;,\n]/).map(x => norm_(x).toUpperCase()).filter(Boolean);
  const sesi = String(o.sesi || '').toUpperCase();
  return { tahun: tahun_(sesi) || String(new Date().getFullYear()), skipJab: skip, sesi: sesi, ce: String(o.ce || '').toUpperCase(), jenis: norm_(o.jenis_ce || 'Pencerapan'), buka: yes_(o.borang_buka), subjek: list.length ? list : SUBJEK_LALAI };
}

/* ================= TAHUN / ARKIB =================
 * Tahun sesuatu rekod = tahun 4 digit dalam lajur sesi (cth. "JUN-DIS 2026" → 2026).
 * Tahun semasa = tahun sesi aktif dalam TETAPAN. Rekod tahun lain dikunci (baca sahaja):
 * tiada edit, permohonan edit, padam atau import. Data lama tidak dipindah atau dipadam. */
function tahun_(sesi) { const m = String(sesi || '').match(/(19|20)\d{2}/g); return m ? m[m.length - 1] : ''; }
function arkib_(sesi, cfg) { return tahun_(sesi) !== (cfg || cfg_()).tahun; }
function msgArkib_(sesi) { return 'Penilaian tahun ' + (tahun_(sesi) || 'lama') + ' telah diarkibkan dan tidak boleh diubah.'; }

function arkibStaf_() {
  const o = {};
  readTable_('STAF_ARKIB').forEach(r => {
    const y = String(r.tahun).trim(); if (!y) return;
    const a = o[y] = o[y] || { staf: [], subj: {} };
    const nama = norm_(r.nama).toUpperCase(); if (!nama) return;
    a.staf.push({ nama: nama, jabatan: jab_(r.jabatan), unit: norm_(r.unit).toUpperCase() });
    if (r.subjek) a.subj[nama] = norm_(r.subjek).toUpperCase();
  });
  return o;
}

// Tutup tahun semasa dan buka tahun baharu (Super Admin sahaja)
function mulaTahun_(admin, req) {
  const cfg = cfg_();
  const lama = cfg.tahun, baru = String(req.tahun || '').trim();
  const sesi = norm_(req.sesi).toUpperCase();
  if (!/^\d{4}$/.test(baru) || Number(baru) <= Number(lama)) return { ok: false, error: 'Tahun baharu mesti selepas ' + lama + '.' };
  if (String(req.sahkan || '').trim() !== baru) return { ok: false, error: 'Taip ' + baru + ' untuk sahkan.' };
  if (tahun_(sesi) !== baru) return { ok: false, error: 'Sesi mesti mengandungi tahun ' + baru + ', cth. JUN-DIS ' + baru + '.' };
  // 1. Sandaran penuh Google Sheet sebelum apa-apa diubah
  let backup = '';
  try {
    const stamp = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyyMMdd_HHmm');
    backup = DriveApp.getFileById(ss_().getId()).makeCopy('SANDARAN Penilaian Pensyarah ' + lama + ' (' + stamp + ')', folder_()).getUrl();
  } catch (e) { return { ok: false, error: 'Sandaran Google Sheet gagal, tiada apa-apa diubah: ' + (e && e.message || e) }; }
  return withLock_(() => {
    // 2. Simpan salinan senarai staf tahun lama (ganti jika pernah disimpan)
    const sh = sheet_('STAF_ARKIB');
    const h = header_(sh, 'STAF_ARKIB');
    const vals = sh.getDataRange().getValues();
    const keep = vals.filter((r, i) => i === 0 || String(r[h.indexOf('tahun')]).trim() !== lama);
    sh.clearContents();
    sh.getRange(1, 1, keep.length, h.length).setValues(keep);
    const now = new Date().toISOString();
    append_('STAF_ARKIB', readStaf_().filter(s => s.aktif).map(s => ({ tahun: lama, emel: s.emel, nama: s.nama, jabatan: s.jabatan, unit: s.unit, subjek: s.subjek, nama_lain: s.nama_lain, masa_simpan: now })));
    // 3. Tutup permohonan edit yang belum selesai
    let tutup = 0;
    readTable_('PERMOHONAN').filter(r => r.status === 'MENUNGGU' || r.status === 'LULUS').forEach(r => {
      patchRow_('PERMOHONAN', r.id, { status: 'DITUTUP', masa_keputusan: now, catatan: 'Tahun ' + lama + ' ditutup', oleh: admin.nama }); tutup++;
    });
    // 4. Buka tahun baharu
    const t = sheet_('TETAPAN');
    const tv = t.getDataRange().getValues();
    [['sesi', sesi], ['borang_buka', 'YA']].forEach(kv => { const r = tv.findIndex(v => v[0] === kv[0]); if (r < 0) tv.push(kv); else tv[r][1] = kv[1]; });
    t.clearContents();
    t.getRange(1, 1, tv.length, 2).setValues(tv);
    log_(admin.emel, 'mula tahun baharu', lama + ' → ' + baru + ' · ' + sesi + ' · sandaran ' + backup);
    return { ok: true, lama: lama, baru: baru, sandaran: backup, permohonanDitutup: tutup, cfg: cfg_() };
  });
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) { } }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function log_(emel, act, det) {
  try { append_('LOG', [{ masa: new Date(), emel: emel, tindakan: act, butiran: det }]); } catch (e) { }
}
