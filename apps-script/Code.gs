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
const FOLDER_NAME = 'Analisa Penilaian Pensyarah - Fail Excel';
const N_ITEM = 30;
const TOKEN_TTL = 21600; // 6 jam

// Senarai subjek lalai (tanpa SL/HL). Admin boleh ubah di halaman Pentadbiran → Tetapan.
const SUBJEK_LALAI = [
  'BAHASA MELAYU', 'ENGLISH B', 'BIOLOGY', 'CHEMISTRY', 'PHYSICS',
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
    .concat(['amalan', 'penambahbaikan', 'penilai', 'jawatan_penilai', 'emel_penilai', 'ref', 'subjek']),
  TETAPAN: ['kunci', 'nilai'],
  LOG: ['masa', 'emel', 'tindakan', 'butiran']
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
    t.getRange(2, 1, 3, 2).setValues([['sesi', 'JUN-DIS 2026'], ['ce', 'CE-1'], ['borang_buka', 'YA']]);
  }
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
  const user = auth_(req.token);
  if (!user) return { ok: false, error: 'SESI_TAMAT' };
  switch (a) {
    case 'changePass': return changePass_(user, req);
    case 'logout': CacheService.getScriptCache().remove('t_' + req.token); return { ok: true };
    case 'me': return me_(user);
    case 'submitEval': return submitEval_(user, req.data);
    case 'deleteOwn': return deleteEval_(user, req.id, false);
  }
  if (user.peranan !== 'ADMIN') return { ok: false, error: 'Tiada kebenaran.' };
  switch (a) {
    case 'importRows': return importRows_(user, req);
    case 'listStaf': return { ok: true, staf: readStaf_().map(s => strip_(s)) };
    case 'saveStaf': return saveStaf_(user, req.rows);
    case 'resetPass': return resetPass_(user, req.emel);
    case 'deleteEval': return deleteEval_(user, req.id, true);
    case 'setCfg': return setCfg_(user, req.cfg);
  }
  return { ok: false, error: 'Tindakan tidak dikenali.' };
}

/* ================= AUTH ================= */
function login_(req) {
  const emel = norm_(req.emel).toLowerCase();
  const pass = String(req.pass || '').trim();
  if (!emel || !pass) return { ok: false, error: 'Isi emel dan kata laluan.' };
  const cache = CacheService.getScriptCache();
  const tries = Number(cache.get('try_' + emel) || 0);
  if (tries >= 5) return { ok: false, error: 'Terlalu banyak cubaan. Cuba lagi selepas 10 minit.' };
  const s = readStaf_().find(x => x.emel === emel && x.aktif);
  let good = false;
  if (s) {
    if (s.hash) good = hash_(s.salt, pass) === s.hash;
    else good = s.no_gaji && pass === s.no_gaji;
  }
  if (!good) {
    cache.put('try_' + emel, String(tries + 1), 600);
    return { ok: false, error: 'Emel atau kata laluan salah.' };
  }
  cache.remove('try_' + emel);
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache.put('t_' + token, emel, TOKEN_TTL);
  log_(emel, 'login', '');
  return { ok: true, token: token, mustChange: !s.hash || s.mesti_tukar };
}

function auth_(token) {
  if (!token) return null;
  const cache = CacheService.getScriptCache();
  const emel = cache.get('t_' + token);
  if (!emel) return null;
  const s = readStaf_().find(x => x.emel === emel && x.aktif);
  if (!s) return null;
  cache.put('t_' + token, emel, TOKEN_TTL);
  return s;
}

function changePass_(user, req) {
  const oldP = String(req.old || '').trim(), newP = String(req.pass || '').trim();
  const okOld = user.hash ? hash_(user.salt, oldP) === user.hash : oldP === user.no_gaji;
  if (!okOld) return { ok: false, error: 'Kata laluan semasa salah.' };
  if (newP.length < 8) return { ok: false, error: 'Kata laluan baharu mesti sekurang-kurangnya 8 aksara.' };
  if (newP === user.no_gaji) return { ok: false, error: 'Kata laluan baharu tidak boleh sama dengan nombor gaji.' };
  const salt = Utilities.getUuid();
  updateStaf_(user.emel, { salt: salt, hash: hash_(salt, newP), mesti_tukar: 'TIDAK' });
  log_(user.emel, 'tukar kata laluan', '');
  return { ok: true };
}

function resetPass_(admin, emel) {
  updateStaf_(String(emel).toLowerCase(), { salt: '', hash: '', mesti_tukar: 'YA' });
  log_(admin.emel, 'reset kata laluan', emel);
  return { ok: true };
}

function hash_(salt, pass) {
  const d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pass, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(d);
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
  const visible = all.filter(e =>
    role === 'ADMIN' ||
    e.pensyarah === user.nama ||
    (role === 'KJ' && (jabOf[e.pensyarah] || e.jabatan) === user.jabatan) ||
    (role === 'KU' && !!user.unit && unitOf[e.pensyarah] === user.unit));
  const given = all.filter(e => e.emel_penilai === user.emel && e.sumber === 'SISTEM');
  const subj = {};
  staf.forEach(s => { if (s.subjek) subj[s.nama] = s.subjek; });
  const clean = e => { const o = Object.assign({}, e); if (role !== 'ADMIN') delete o.emel_penilai; return o; };
  return {
    ok: true,
    user: { emel: user.emel, nama: user.nama, jabatan: user.jabatan, unit: user.unit, peranan: role, mustChange: !user.hash || user.mesti_tukar },
    cfg: cfg,
    staf: staf.map(s => ({ nama: s.nama, jabatan: s.jabatan, unit: s.unit })),
    subj: subj,
    evals: visible.map(clean),
    given: given.map(clean)
  };
}

/* ================= SUBMIT / DELETE ================= */
function submitEval_(user, d) {
  const cfg = cfg_();
  if (!cfg.buka) return { ok: false, error: 'Borang penilaian sedang ditutup.' };
  d = d || {};
  const staf = readStaf_().filter(s => s.aktif);
  const target = staf.find(s => s.nama === norm_(d.pensyarah).toUpperCase());
  if (!target) return { ok: false, error: 'Pensyarah tidak dijumpai dalam senarai staf.' };
  if (target.nama === user.nama) return { ok: false, error: 'Anda tidak boleh menilai diri sendiri.' };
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
  withLock_(() => append_('PENILAIAN', [row]));
  log_(user.emel, 'hantar penilaian', target.nama);
  return { ok: true, id: row.id };
}

function deleteEval_(user, id, isAdmin) {
  return withLock_(() => {
    const sh = sheet_('PENILAIAN');
    const vals = sh.getDataRange().getValues();
    const h = vals[0];
    const ci = h.indexOf('id'), ce = h.indexOf('emel_penilai'), cs = h.indexOf('sumber');
    for (let r = 1; r < vals.length; r++) {
      if (String(vals[r][ci]) === String(id)) {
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
  const rows = (req.rows || []).map(r => {
    const o = {
      id: Utilities.getUuid(), sesi: sesi, ce: ce, masa: r.masa || '', sumber: 'IMPORT',
      jabatan: norm_(r.jabatan).toUpperCase(), pensyarah: norm_(r.pensyarah).toUpperCase(), kelas: norm_(r.kelas).toUpperCase(),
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
    const editable = ['emel', 'nama', 'jabatan', 'no_gaji', 'peranan', 'subjek', 'nama_lain', 'aktif', 'unit'];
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
        no_gaji: String(x.no_gaji || '').trim(), peranan: ['ADMIN', 'KJ', 'KU', 'GURU'].indexOf(String(x.peranan).toUpperCase()) >= 0 ? String(x.peranan).toUpperCase() : 'GURU',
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
    return { ok: true, staf: readStaf_().map(s => strip_(s)) };
  });
}

function setCfg_(admin, c) {
  const map = { sesi: norm_(c.sesi).toUpperCase(), ce: norm_(c.ce).toUpperCase(), borang_buka: c.buka ? 'YA' : 'TIDAK' };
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
function sheet_(n) { const s = ss_().getSheetByName(n); if (!s) throw new Error('Tab ' + n + ' tiada. Jalankan setup().'); return s; }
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
    emel: String(s.emel || '').trim().toLowerCase(), nama: norm_(s.nama).toUpperCase(), jabatan: norm_(s.jabatan).toUpperCase(),
    no_gaji: String(s.no_gaji == null ? '' : s.no_gaji).trim(), peranan: String(s.peranan || 'GURU').toUpperCase().trim() || 'GURU',
    subjek: norm_(s.subjek).toUpperCase(), unit: norm_(s.unit).toUpperCase(), nama_lain: String(s.nama_lain || ''), aktif: s.aktif === '' ? true : yes_(s.aktif),
    salt: String(s.salt || ''), hash: String(s.hash || ''), mesti_tukar: s.mesti_tukar === '' ? true : yes_(s.mesti_tukar)
  })).filter(s => s.nama);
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
      jabatan: norm_(r.jabatan).toUpperCase(), pensyarah: norm_(r.pensyarah).toUpperCase(), kelas: String(r.kelas || ''), sk: sk,
      amalan: String(r.amalan || ''), pb: String(r.penambahbaikan || ''), penilai: String(r.penilai || ''),
      jawatan: String(r.jawatan_penilai || ''), emel_penilai: String(r.emel_penilai || '').toLowerCase(), ref: String(r.ref || ''),
      subjek: norm_(r.subjek).toUpperCase()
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
  return { sesi: String(o.sesi || '').toUpperCase(), ce: String(o.ce || '').toUpperCase(), buka: yes_(o.borang_buka), subjek: list.length ? list : SUBJEK_LALAI };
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
