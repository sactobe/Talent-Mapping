/**
 * OSPD TALENT MAPPING — Google Apps Script Web App
 * ------------------------------------------------------
 * Alur:
 *  1. Halaman "Welcome to OSPD Talent Mapping" → login (username + password).
 *  2. Akun terhubung ke nama atasan di Master_Karyawan (kolom Atasan Langsung / Tidak Langsung).
 *  3. Setelah login: pilih cabang → pilih manpower (hanya bawahan akun tsb) → isi observasi.
 *
 * Password:
 *  - Login pertama memakai "Password Default" di sheet Config, lalu wajib diganti.
 *  - Password disimpan dalam bentuk hash (tidak bisa dibaca siapa pun).
 *  - Lupa password → admin reset lewat menu "OSPD Talent Mapping → Reset password"
 *    (atau hapus isi kolom Password Hash di sheet Akun). Password kembali ke default.
 *
 * Pemasangan:
 *  1. Spreadsheet → Extensions → Apps Script. Tempel Code.gs dan file HTML "Index".
 *  2. Jalankan setup() sekali (izinkan akses).
 *  3. Isi Master_Karyawan & Item_Observasi → menu OSPD Talent Mapping → Sinkronkan akun atasan.
 *  4. Deploy → Web app (Execute as: Me, Who has access: Anyone).
 */

const SPREADSHEET_ID = ''; // isi hanya jika script dibuat terpisah dari spreadsheet

const SH = {
  CONFIG: 'Config',
  MASTER: 'Master_Karyawan',
  AKUN: 'Akun',
  ITEM: 'Item_Observasi',
  RESP: 'Respon',
  DETAIL: 'Respon_Detail'
};

const HEADERS = {
  Config: ['Kunci', 'Nilai', 'Keterangan'],
  Master_Karyawan: ['NIK', 'Main Branch', 'Branch/ Depo', 'Nama', 'Job Title', 'Grade', 'Segmentasi',
    'Atasan Langsung', 'Atasan Tidak Langsung', 'Status'],
  Akun: ['Username', 'Nama Atasan', 'Status', 'Wajib Ganti Password', 'Password Hash', 'Salt',
    'Terakhir Login', 'Terakhir Ganti Password'],
  Item_Observasi: ['Kode', 'Aspek', 'Indikator', 'Panduan', 'Tipe', 'Wajib', 'Urutan', 'Aktif'],
  Respon: ['ID', 'Timestamp', 'Periode', 'Nama Penilai', 'Peran Penilai', 'Cabang Dipilih',
    'NIK', 'Main Branch', 'Branch/ Depo', 'Nama', 'Job Title', 'Grade', 'Segmentasi',
    'Rata-rata Total', 'Ringkasan Aspek', 'Catatan Umum', 'Jumlah Revisi', 'Username Penilai'],
  Respon_Detail: ['ID', 'Timestamp', 'Periode', 'Nama Penilai', 'Peran Penilai', 'NIK', 'Nama',
    'Main Branch', 'Branch/ Depo', 'Job Title', 'Grade', 'Segmentasi',
    'Aspek', 'Kode', 'Indikator', 'Skor', 'Jawaban Teks']
};

const SESSION_HOURS = 6;
const MAX_FAIL = 5;          // percobaan login gagal sebelum dikunci
const LOCK_MINUTES = 15;
const MIN_PW_LEN = 6;

/* =========================== WEB APP =========================== */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('OSPD Talent Mapping')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** Info untuk halaman welcome (tanpa login). */
function getPublicInfo() {
  const cfg = getConfig_();
  return {
    judul: String(cfg['Judul'] || 'OSPD Talent Mapping'),
    perusahaan: String(cfg['Nama Perusahaan'] || ''),
    periode: String(cfg['Periode'] || '').trim()
  };
}

/* ---------- AUTENTIKASI ---------- */

function login(username, password) {
  username = String(username || '').trim();
  password = String(password || '');
  if (!username || !password) throw new Error('Username dan password wajib diisi.');

  const cache = CacheService.getScriptCache();
  const failKey = 'fail_' + key_(username);
  const fails = Number(cache.get(failKey) || 0);
  if (fails >= MAX_FAIL) throw new Error('Terlalu banyak percobaan gagal. Coba lagi dalam ' + LOCK_MINUTES + ' menit.');

  const akun = findAkun_(username);
  const ok = akun && isActive_(akun.row['Status']) && checkPassword_(akun.row, password);
  if (!ok) {
    cache.put(failKey, String(fails + 1), LOCK_MINUTES * 60);
    throw new Error('Username atau password salah.');
  }
  cache.remove(failKey);

  const mustChange = !String(akun.row['Password Hash'] || '').trim() || yes_(akun.row['Wajib Ganti Password']);
  akun.sh.getRange(akun.row._row, colIndex_(akun.header, 'Terakhir Login')).setValue(new Date());

  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  putSession_(token, { u: String(akun.row['Username']).trim(), nama: col_(akun.row, 'Nama Atasan'), mc: mustChange });
  return { token: token, mustChange: mustChange };
}

function logout(token) {
  if (token) CacheService.getScriptCache().remove('sess_' + token);
  return true;
}

function changePassword(token, oldPw, newPw) {
  const s = requireSession_(token, true);
  newPw = String(newPw || '');
  if (newPw.length < MIN_PW_LEN) throw new Error('Password baru minimal ' + MIN_PW_LEN + ' karakter.');
  if (newPw === String(getConfig_()['Password Default'] || '')) throw new Error('Password baru tidak boleh sama dengan password default.');

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const akun = findAkun_(s.u);
    if (!akun) throw new Error('Akun tidak ditemukan.');
    if (!checkPassword_(akun.row, String(oldPw || ''))) throw new Error('Password lama salah.');

    const salt = Utilities.getUuid();
    const h = akun.header;
    const r = akun.row._row;
    akun.sh.getRange(r, colIndex_(h, 'Salt')).setValue(salt);
    akun.sh.getRange(r, colIndex_(h, 'Password Hash')).setValue(hash_(newPw, salt));
    akun.sh.getRange(r, colIndex_(h, 'Wajib Ganti Password')).setValue('Tidak');
    akun.sh.getRange(r, colIndex_(h, 'Terakhir Ganti Password')).setValue(new Date());
  } finally {
    lock.releaseLock();
  }
  s.mc = false;
  putSession_(token, s);
  return true;
}

/* ---------- DATA (butuh login) ---------- */

/** Data setelah login: profil, item, skala, daftar cabang bawahan. */
function getSession(token) {
  const s = requireSession_(token, true);
  const cfg = getConfig_();
  const cabang = {};
  manpowerOf_(s.nama, '').forEach(e => { if (e.cabang) cabang[e.cabang] = true; });
  return {
    nama: s.nama,
    username: s.u,
    mustChange: !!s.mc,
    judul: String(cfg['Judul'] || 'OSPD Talent Mapping'),
    periode: String(cfg['Periode'] || '').trim(),
    open: isOpen_(cfg),
    items: getItems_(),
    scale: parseScale_(cfg['Skala']),
    cabang: Object.keys(cabang).sort()
  };
}

function getManpower(token, cabang) {
  const s = requireSession_(token);
  const periode = String(getConfig_()['Periode'] || '').trim();
  const list = manpowerOf_(s.nama, cabang);
  const done = {};
  readTable_(SH.RESP).rows.forEach(r => {
    if (String(r['Periode']).trim() === periode && norm_(r['Nama Penilai']) === norm_(s.nama)) {
      done[String(r['NIK']).trim()] = {
        ts: fmtDate_(r['Timestamp']),
        avg: r['Rata-rata Total'] === '' ? null : Number(r['Rata-rata Total'])
      };
    }
  });
  list.forEach(e => { e.status = done[e.nik] || null; });
  return list;
}

function getResponse(token, nik) {
  const s = requireSession_(token);
  const periode = String(getConfig_()['Periode'] || '').trim();
  nik = String(nik).trim();
  if (!manpowerOf_(s.nama, '').some(e => e.nik === nik)) throw new Error('Akses ditolak.');

  const resp = readTable_(SH.RESP).rows.find(r =>
    String(r['Periode']).trim() === periode && norm_(r['Nama Penilai']) === norm_(s.nama) &&
    String(r['NIK']).trim() === nik);
  if (!resp) return null;

  const answers = {};
  readTable_(SH.DETAIL).rows.forEach(r => {
    if (String(r['ID']) === String(resp['ID'])) {
      answers[String(r['Kode'])] = {
        skor: r['Skor'] === '' ? null : Number(r['Skor']),
        teks: String(r['Jawaban Teks'] || '')
      };
    }
  });
  return { catatan: String(resp['Catatan Umum'] || ''), answers: answers };
}

/** payload = {cabang, nik, answers:{kode:{skor,teks}}, catatan} */
function submitObservation(token, payload) {
  const s = requireSession_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cfg = getConfig_();
    if (!isOpen_(cfg)) throw new Error('Pengisian observasi sedang ditutup oleh admin.');

    const periode = String(cfg['Periode'] || '').trim();
    const cabangDipilih = String(payload.cabang || '').trim();
    const emp = manpowerOf_(s.nama, cabangDipilih).find(e => e.nik === String(payload.nik).trim());
    if (!emp) throw new Error('Manpower ini bukan bawahan Anda pada cabang tersebut.');

    const items = getItems_();
    const validScore = new Set(parseScale_(cfg['Skala']).map(x => x.v));
    const tz = Session.getScriptTimeZone();
    const now = new Date();
    const answers = payload.answers || {};
    const detail = [];
    const allScores = [];
    const perAspek = {};

    items.forEach(it => {
      const a = answers[it.kode] || {};
      if (it.tipe === 'SKALA') {
        const sc = Number(a.skor);
        if (!validScore.has(sc)) {
          if (it.wajib) throw new Error('Item "' + it.indikator + '" belum dinilai.');
          detail.push([it.aspek, it.kode, it.indikator, '', '']);
          return;
        }
        allScores.push(sc);
        (perAspek[it.aspek] = perAspek[it.aspek] || []).push(sc);
        detail.push([it.aspek, it.kode, it.indikator, sc, '']);
      } else {
        const t = String(a.teks || '').trim();
        if (!t && it.wajib) throw new Error('Item "' + it.indikator + '" wajib diisi.');
        detail.push([it.aspek, it.kode, it.indikator, '', t]);
      }
    });

    const avg = arr => Math.round(arr.reduce((x, y) => x + y, 0) / arr.length * 100) / 100;
    const avgTotal = allScores.length ? avg(allScores) : '';
    const ringkasan = Object.keys(perAspek).map(k => k + ': ' + avg(perAspek[k]).toFixed(2)).join(' | ');
    const catatan = String(payload.catatan || '').trim();

    const resp = readTable_(SH.RESP);
    const existing = resp.rows.find(r =>
      String(r['Periode']).trim() === periode && norm_(r['Nama Penilai']) === norm_(s.nama) &&
      String(r['NIK']).trim() === emp.nik);

    let id, rev = 0;
    if (existing) {
      id = String(existing['ID']);
      rev = Number(existing['Jumlah Revisi'] || 0) + 1;
      deleteDetailById_(id);
    } else {
      id = 'OBS-' + Utilities.formatDate(now, tz, 'yyMMddHHmmss') + '-' + Math.floor(100 + Math.random() * 900);
    }

    const row = [id, now, periode, emp.atasanNama, emp.peran, cabangDipilih, emp.nik, emp.mainBranch,
      emp.branch, emp.nama, emp.jabatan, emp.grade, emp.segmentasi, avgTotal, ringkasan, catatan, rev, s.u];
    const rowNum = existing ? existing._row : resp.sh.getLastRow() + 1;
    resp.sh.getRange(rowNum, 1, 1, row.length).setValues([row]);

    const det = ss_().getSheetByName(SH.DETAIL);
    const detRows = detail.map(d => [id, now, periode, emp.atasanNama, emp.peran, emp.nik, emp.nama,
      emp.mainBranch, emp.branch, emp.jabatan, emp.grade, emp.segmentasi].concat(d));
    if (detRows.length) det.getRange(det.getLastRow() + 1, 1, detRows.length, detRows[0].length).setValues(detRows);

    return { ok: true, id: id, avg: avgTotal === '' ? null : avgTotal, ts: fmtDate_(now), updated: !!existing };
  } finally {
    lock.releaseLock();
  }
}

/* =========================== MENU ADMIN (di spreadsheet) =========================== */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('OSPD Talent Mapping')
    .addItem('Sinkronkan akun atasan dari Master', 'menuSyncAkun')
    .addItem('Reset password (baris terpilih di sheet Akun)', 'menuResetPassword')
    .addSeparator()
    .addItem('Setup / perbaiki sheet', 'setup')
    .addToUi();
}

function menuSyncAkun() {
  const n = syncAkun();
  SpreadsheetApp.getUi().alert(n ? n + ' akun baru ditambahkan ke sheet Akun.' : 'Semua atasan sudah punya akun. Tidak ada akun baru.');
}

function menuResetPassword() {
  const ui = SpreadsheetApp.getUi();
  const sh = ss_().getActiveSheet();
  if (sh.getName() !== SH.AKUN) { ui.alert('Buka sheet "Akun" lalu pilih baris akun yang akan di-reset.'); return; }
  const header = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const rows = [];
  (sh.getActiveRangeList() ? sh.getActiveRangeList().getRanges() : [sh.getActiveRange()]).forEach(rg => {
    for (let r = rg.getRow(); r < rg.getRow() + rg.getNumRows(); r++) if (r > 1 && r <= sh.getLastRow()) rows.push(r);
  });
  if (!rows.length) { ui.alert('Pilih minimal satu baris akun (bukan header).'); return; }

  const names = rows.map(r => sh.getRange(r, colIndex_(header, 'Username')).getValue() + ' – ' +
    sh.getRange(r, colIndex_(header, 'Nama Atasan')).getValue());
  const ok = ui.alert('Reset password ke default?', names.join('\n'), ui.ButtonSet.YES_NO);
  if (ok !== ui.Button.YES) return;

  rows.forEach(r => resetRow_(sh, header, r));
  ui.alert(rows.length + ' akun di-reset. Password kembali ke: ' + String(getConfig_()['Password Default'] || '(Password Default di Config)'));
}

/** Tambahkan akun untuk setiap nama atasan di master yang belum punya akun. Username default = NIK atasan. */
function syncAkun() {
  const akun = readTable_(SH.AKUN);
  const have = {}, usedU = {};
  akun.rows.forEach(r => { have[norm_(col_(r, 'Nama Atasan'))] = true; usedU[key_(r['Username'])] = true; });

  const master = readTable_(SH.MASTER).rows;
  const nikByName = {};
  master.forEach(r => { const n = norm_(col_(r, 'Nama')); if (n && !nikByName[n]) nikByName[n] = col_(r, 'NIK'); });

  const add = [];
  const seen = {};
  master.forEach(r => {
    [col_(r, 'Atasan Langsung'), col_(r, 'Atasan Tidak Langsung')].forEach(nama => {
      const k = norm_(nama);
      if (!k || have[k] || seen[k]) return;
      seen[k] = true;
      let u = nikByName[k] || nama.toLowerCase().replace(/[^a-z0-9]+/g, '.').replace(/^\.|\.$/g, '');
      let base = u, i = 2;
      while (usedU[key_(u)]) u = base + i++;
      usedU[key_(u)] = true;
      add.push([u, nama, 'Aktif', 'Ya', '', '', '', '']);
    });
  });
  if (add.length) akun.sh.getRange(akun.sh.getLastRow() + 1, 1, add.length, add[0].length).setValues(add);
  return add.length;
}

/* =========================== SETUP =========================== */

function setup() {
  const ss = ss_();
  Object.keys(HEADERS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() <= 1) {
      if (sh.getLastColumn() > 0) sh.getRange(1, 1, 1, sh.getLastColumn()).clearContent();
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]])
        .setFontWeight('bold').setBackground('#1f3a5f').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
  });

  ss.getSheetByName(SH.MASTER).getRange('A:A').setNumberFormat('@');
  ss.getSheetByName(SH.AKUN).getRange('A:A').setNumberFormat('@');
  ss.getSheetByName(SH.RESP).getRange('G:G').setNumberFormat('@');
  ss.getSheetByName(SH.DETAIL).getRange('F:F').setNumberFormat('@');

  const cfg = ss.getSheetByName(SH.CONFIG);
  const defaults = [
    ['Judul', 'OSPD Talent Mapping', 'Judul yang tampil di aplikasi'],
    ['Periode', '2026-H2', 'Periode aktif. Ganti saat periode baru; data lama tetap tersimpan'],
    ['Skala', '1=Sangat Kurang;2=Kurang;3=Cukup;4=Baik;5=Sangat Baik', 'Format angka=label, dipisah titik koma'],
    ['Form Dibuka', 'Ya', 'Isi "Tidak" untuk menutup pengisian'],
    ['Filter Cabang', 'Branch/ Depo', 'Kolom untuk droplist cabang: "Branch/ Depo" atau "Main Branch"'],
    ['Password Default', 'OSPD2026', 'Password login pertama & setelah reset. Pengguna wajib menggantinya']
  ];
  const existingKeys = cfg.getLastRow() > 1
    ? cfg.getRange(2, 1, cfg.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  const missing = defaults.filter(d => existingKeys.indexOf(d[0]) < 0);
  if (missing.length) cfg.getRange(cfg.getLastRow() + 1, 1, missing.length, 3).setValues(missing);

  const item = ss.getSheetByName(SH.ITEM);
  if (item.getLastRow() === 1) {
    item.getRange(2, 1, 3, 8).setValues([
      ['P01', 'Performance', 'CONTOH – ganti dengan item Anda', 'Panduan singkat untuk penilai (opsional)', 'SKALA', 'Ya', 1, 'Ya'],
      ['K01', 'Potential', 'CONTOH – ganti dengan item Anda', '', 'SKALA', 'Ya', 2, 'Ya'],
      ['C01', 'Catatan Observasi', 'CONTOH – pertanyaan isian bebas', '', 'TEKS', 'Tidak', 3, 'Ya']
    ]);
  }

  const ms = ss.getSheetByName(SH.MASTER);
  if (ms.getLastRow() === 1) {
    ms.getRange(2, 1, 3, 10).setValues([
      ['00123', 'Jakarta', 'Depo Ciledug', 'Contoh Teknisi A', 'Teknisi', 'G3', 'Teknisi', 'Contoh Kepala Depo', 'Contoh Branch Manager', 'Aktif'],
      ['00124', 'Jakarta', 'Depo Ciledug', 'Contoh Teknisi B', 'Teknisi', 'G3', 'Teknisi', 'Contoh Kepala Depo', 'Contoh Branch Manager', 'Aktif'],
      ['00087', 'Jakarta', 'Depo Ciledug', 'Contoh Kepala Depo', 'Kepala Depo', 'G5', 'Leader', 'Contoh Branch Manager', '', 'Aktif']
    ]);
  }

  // kolom hash & salt disembunyikan agar rapi
  const ak = ss.getSheetByName(SH.AKUN);
  ak.hideColumns(5, 2);

  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Lembar1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);

  syncAkun();
}

/* =========================== HELPERS =========================== */

function ss_() {
  const ss = SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Spreadsheet tidak ditemukan. Buka Apps Script lewat Extensions → Apps Script di spreadsheet, atau isi SPREADSHEET_ID.');
  return ss;
}

function norm_(s) { return String(s == null ? '' : s).replace(/\s+/g, ' ').trim().toLowerCase(); }
function key_(s) { return String(s == null ? '' : s).toLowerCase().replace(/[^a-z0-9]/g, ''); }
function yes_(s) { return ['ya', 'y', 'yes', 'true', '1', 'aktif'].indexOf(norm_(s)) > -1; }
function isActive_(s) { return String(s == null ? '' : s).trim() === '' || yes_(s); }
function isOpen_(cfg) { const v = cfg['Form Dibuka']; return v === undefined || v === '' || yes_(v); }

function fmtDate_(d) {
  if (!(d instanceof Date)) return String(d || '');
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm');
}

function colIndex_(header, name) {
  const i = header.findIndex(h => key_(h) === key_(name));
  if (i < 0) throw new Error('Kolom "' + name + '" tidak ditemukan.');
  return i + 1;
}

function col_(r, name) {
  const v = r['~' + key_(name)];
  return String(v == null ? '' : v).replace(/\s+/g, ' ').trim();
}

function readTable_(name) {
  let sh = ss_().getSheetByName(name);
  if (!sh) { setup(); sh = ss_().getSheetByName(name); }
  if (!sh) throw new Error('Sheet "' + name + '" tidak ditemukan dan gagal dibuat otomatis.');
  const values = sh.getDataRange().getValues();
  const header = (values.shift() || []).map(h => String(h).trim());
  const rows = values.map((r, i) => {
    const o = { _row: i + 2 };
    header.forEach((h, j) => { o[h] = r[j]; o['~' + key_(h)] = r[j]; });
    return o;
  });
  return { sh: sh, header: header, rows: rows };
}

function getConfig_() {
  const c = {};
  readTable_(SH.CONFIG).rows.forEach(r => {
    const k = String(r['Kunci'] || '').trim();
    if (k) c[k] = r['Nilai'];
  });
  return c;
}

function parseScale_(s) {
  const out = String(s || '1;2;3;4;5').split(';').filter(p => p.trim()).map(p => {
    const parts = p.split('=');
    return { v: Number(String(parts[0]).trim()), label: parts.slice(1).join('=').trim() };
  }).filter(x => !isNaN(x.v));
  return out.length ? out : [1, 2, 3, 4, 5].map(v => ({ v: v, label: '' }));
}

function getItems_() {
  return readTable_(SH.ITEM).rows
    .filter(r => String(r['Kode']).trim() && String(r['Indikator']).trim() && (r['Aktif'] === '' || yes_(r['Aktif'])))
    .sort((a, b) => (Number(a['Urutan']) || 9999) - (Number(b['Urutan']) || 9999))
    .map(r => ({
      kode: String(r['Kode']).trim(),
      aspek: String(r['Aspek'] || 'Umum').trim(),
      indikator: String(r['Indikator']).trim(),
      panduan: String(r['Panduan'] || '').trim(),
      tipe: norm_(r['Tipe']) === 'teks' ? 'TEKS' : 'SKALA',
      wajib: r['Wajib'] === '' ? true : yes_(r['Wajib'])
    }));
}

/* ---------- akun & sesi ---------- */

function hash_(pw, salt) {
  let h = salt + '|' + pw;
  for (let i = 0; i < 100; i++) {
    const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h, Utilities.Charset.UTF_8);
    h = bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
  }
  return h;
}

function checkPassword_(row, pw) {
  const stored = String(row['Password Hash'] || '').trim();
  if (!stored) { // belum pernah ganti / baru di-reset → pakai password default
    const def = String(getConfig_()['Password Default'] || '');
    return def !== '' && pw === def;
  }
  return hash_(pw, String(row['Salt'] || '')) === stored;
}

function findAkun_(username) {
  const t = readTable_(SH.AKUN);
  const row = t.rows.find(r => key_(r['Username']) === key_(username) && String(r['Username']).trim() !== '');
  return row ? { sh: t.sh, header: t.header, row: row } : null;
}

function resetRow_(sh, header, r) {
  sh.getRange(r, colIndex_(header, 'Password Hash')).setValue('');
  sh.getRange(r, colIndex_(header, 'Salt')).setValue('');
  sh.getRange(r, colIndex_(header, 'Wajib Ganti Password')).setValue('Ya');
}

function putSession_(token, s) {
  CacheService.getScriptCache().put('sess_' + token, JSON.stringify(s), SESSION_HOURS * 3600);
}

/** Validasi token. allowMustChange=false → tolak akses data sebelum password default diganti. */
function requireSession_(token, allowMustChange) {
  const raw = token ? CacheService.getScriptCache().get('sess_' + token) : null;
  if (!raw) throw new Error('SESSION_EXPIRED');
  const s = JSON.parse(raw);
  const akun = findAkun_(s.u); // akun dinonaktifkan → sesi langsung tidak berlaku
  if (!akun || !isActive_(akun.row['Status'])) {
    CacheService.getScriptCache().remove('sess_' + token);
    throw new Error('SESSION_EXPIRED');
  }
  s.nama = col_(akun.row, 'Nama Atasan');
  if (s.mc && !allowMustChange) throw new Error('Silakan ganti password default terlebih dahulu.');
  putSession_(token, s); // perpanjang sesi
  return s;
}

/* ---------- karyawan ---------- */

function activeEmployees_() {
  const filterCol = key_(getConfig_()['Filter Cabang'] || 'Branch/ Depo') === 'mainbranch' ? 'Main Branch' : 'Branch/ Depo';
  return readTable_(SH.MASTER).rows
    .filter(r => col_(r, 'NIK') && isActive_(col_(r, 'Status')))
    .map(r => ({
      nik: col_(r, 'NIK'),
      mainBranch: col_(r, 'Main Branch'),
      branch: col_(r, 'Branch/ Depo'),
      nama: col_(r, 'Nama'),
      jabatan: col_(r, 'Job Title'),
      grade: col_(r, 'Grade'),
      segmentasi: col_(r, 'Segmentasi'),
      cabang: col_(r, filterCol),
      atasanL: col_(r, 'Atasan Langsung'),
      atasanTL: col_(r, 'Atasan Tidak Langsung')
    }));
}

/** Bawahan langsung & tidak langsung dari atasan tsb (cabang kosong = semua cabang). */
function manpowerOf_(atasan, cabang) {
  const a = norm_(atasan), c = norm_(cabang);
  if (!a) return [];
  const list = [];
  activeEmployees_().forEach(e => {
    if (c && norm_(e.cabang) !== c) return;
    let peran = '';
    if (norm_(e.atasanL) === a) peran = 'Atasan Langsung';
    else if (norm_(e.atasanTL) === a) peran = 'Atasan Tidak Langsung';
    if (!peran) return;
    list.push({
      nik: e.nik, nama: e.nama, jabatan: e.jabatan, grade: e.grade, segmentasi: e.segmentasi,
      mainBranch: e.mainBranch, branch: e.branch, cabang: e.cabang,
      peran: peran, atasanNama: peran === 'Atasan Langsung' ? e.atasanL : e.atasanTL
    });
  });
  list.sort((x, y) => x.nama.localeCompare(y.nama));
  return list;
}

function deleteDetailById_(id) {
  const sh = ss_().getSheetByName(SH.DETAIL);
  const last = sh.getLastRow();
  if (last < 2) return;
  const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
  const blocks = [];
  let start = -1;
  for (let i = 0; i <= ids.length; i++) {
    const match = i < ids.length && ids[i] === id;
    if (match && start < 0) start = i;
    if (!match && start >= 0) { blocks.push([start + 2, i - start]); start = -1; }
  }
  for (let b = blocks.length - 1; b >= 0; b--) sh.deleteRows(blocks[b][0], blocks[b][1]);
}
function getUserRole() {
  const email = Session.getActiveUser().getEmail().toLowerCase();
  const admins = (PropertiesService.getScriptProperties()
      .getProperty('SUPER_USERS') || '')
    .split(',')
    .map(value => value.trim().toLowerCase())
    .filter(Boolean);

  return {
    email: email,
    isSuperUser: Boolean(email) && admins.includes(email)
  };
}

function getAdminData() {
  const user = getUserRole();
  if (!user.isSuperUser) {
    throw new Error('Akses ditolak.');
  }

  // Letakkan operasi/data khusus admin di sini.
  return { message: 'Akses admin diberikan.' };
}
