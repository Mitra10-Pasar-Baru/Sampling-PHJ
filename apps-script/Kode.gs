/**
 * SAMPLING PRICE TAG PHJ - Mitra10 Pasar Baru
 * Google Apps Script web app: bisa dibuka siapa saja lewat link, tanpa akun.
 * Semua data (Google Sheet) dan foto tersimpan di Google Drive pemilik script.
 *
 * Langkah pasang singkat: jalankan fungsi setup() sekali, lalu Deploy > Web app
 * (Execute as: Me, Who has access: Anyone). Lihat PANDUAN_PASANG untuk detail.
 */

// ====== KONFIGURASI ======
const CFG = {
  FOLDER_ID: '1StoXsZcPsBIZpgydu_7JcUyPji-BEB_o', // folder "Arsip Price Tag PHJ - Mitra10 Pasar Baru"
  STORE: 'Mitra10 Pasar Baru - TGR',
  TZ: 'Asia/Jakarta',
  KEEP_DAYS: 60 // data di sheet lebih tua dari ini dipindah keluar (arsip PDF/CSV tetap di Drive)
};
const HEAD = {
  Tarikan: ['date', 'count', 'cats', 'site', 'by', 'at', 'archived', 'archiveUrl'],
  Items: ['date', 'code', 'barcode', 'cat', 'desc', 'uom', 'old', 'new', 'end', 'mb'],
  Checks: ['key', 'date', 'week', 'role', 'code', 'r', 'prices', 'photoId', 'by', 't', 'note', 'lama'],
  Samples: ['id', 'keys', 'dates', 'pct', 'by', 'at'],
  Settings: ['key', 'value', 'keterangan']
};
// Laporan ke-2: update POP dari "Report Promosi Discount". Sheet-nya dibuat otomatis saat pertama dipakai (tidak perlu setup()).
// 8 kolom pertama PopTarikan dan 10 kolom pertama PopItems sama dengan Tarikan/Items, supaya kode yang sama bisa dipakai.
HEAD.PopTarikan = HEAD.Tarikan.concat(['total', 'snap', 'pasang', 'copot']);
HEAD.PopItems = HEAD.Items.concat(['disc', 'start', 'stok', 'jenis', 'promoNo']); // desc=nama item, uom=nama promo, old=harga normal, new=harga promo (net)
HEAD.PopChecks = HEAD.Checks.slice();
const KINDS = {
  phj: { tar: 'Tarikan', items: 'Items', checks: 'Checks', smp: '', label: 'PHJ', foto: 'Foto' },
  pop: { tar: 'PopTarikan', items: 'PopItems', checks: 'PopChecks', smp: 'P', label: 'POP', foto: 'Foto POP' }
};
function K_(kind) { return KINDS[kind === 'pop' ? 'pop' : 'phj']; }
const ROLES = { TL: 'TL Commercial', MOD: 'MOD', SM: 'Store Manager' };

// ====== SETUP (jalankan sekali dari editor) ======
function setup() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const id = props.getProperty('DB_ID');
  if (id) ss = SpreadsheetApp.openById(id);
  else {
    ss = SpreadsheetApp.create('Database Sampling Price Tag PHJ');
    DriveApp.getFileById(ss.getId()).moveTo(rootFolder_());
    props.setProperty('DB_ID', ss.getId());
  }
  ss.setSpreadsheetTimeZone(CFG.TZ);
  Object.keys(HEAD).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), name === 'Items' ? 9 : HEAD[name].length).setNumberFormat('@');
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  const cur = settings_(true);
  const pin = function () { return String(Math.floor(1000 + Math.random() * 9000)); };
  const defaults = [
    ['jam', '08:00', 'Jam buka toko = batas waktu pasang price tag'],
    ['mod', '10', 'Persen sampel MOD per kategori per hari'],
    ['sm', '50', 'Target persen sampel SM per minggu'],
    ['PIN_TL', pin(), 'PIN untuk TL Commercial (boleh diganti)'],
    ['PIN_MOD', pin(), 'PIN untuk MOD (boleh diganti)'],
    ['PIN_SM', pin(), 'PIN untuk Store Manager / admin (boleh diganti)']
  ];
  const sh = ss.getSheetByName('Settings');
  defaults.forEach(function (d) { if (!(d[0] in cur)) sh.appendRow(d); });

  folder_(rootFolder_(), '_masuk');
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyArchive') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyArchive').timeBased().everyDays(1).atHour(6).inTimezone(CFG.TZ).create();

  const s = settings_(true);
  Logger.log('SETUP SELESAI. Database: ' + ss.getUrl());
  Logger.log('PIN TL=' + s.PIN_TL + '  PIN MOD=' + s.PIN_MOD + '  PIN SM=' + s.PIN_SM + ' (lihat/ubah di sheet Settings)');
}

// ====== WEB APP ======
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Sampling Price Tag PHJ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .addMetaTag('mobile-web-app-capable', 'yes')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ====== API untuk tampilan di luar script.google.com (mis. GitHub Pages) ======
// Halaman luar mengirim POST {fn, args} ke link /exec; jawabannya JSON {result} atau {error}.
// Tidak bergantung pada akun Google yang login di browser, jadi bebas masalah login ganda.
const API = { boot: boot, login: login, getDay: getDay, uploadTarikan: uploadTarikan, readTag: readTag,
  discardPhoto: discardPhoto, getPhoto: getPhoto, saveCheck: saveCheck, makeSample: makeSample,
  saveSettings: saveSettings, getReport: getReport, archiveNow: archiveNow, init: init, sync: sync, uploadPromo: uploadPromo, uploadStok: uploadStok };
function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!Object.prototype.hasOwnProperty.call(API, req.fn)) throw new Error('Fungsi tidak dikenal: ' + req.fn);
    out = { result: API[req.fn].apply(null, req.args || []) };
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// ====== HELPERS ======
let SS_ = null; // spreadsheet dibuka sekali per eksekusi
function ss_() {
  if (SS_) return SS_;
  const id = PropertiesService.getScriptProperties().getProperty('DB_ID');
  if (!id) throw new Error('Program belum di-setup. Pemilik perlu menjalankan setup() sekali.');
  SS_ = SpreadsheetApp.openById(id);
  return SS_;
}
function sheet_(name) {
  const ss = ss_();
  return ss.getSheetByName(name) || ensureSheet_(ss, name);
}
/** Buat sheet baru (mis. PopTarikan) berisi baris judul saja. Tanpa setNumberFormat: put_() yang menjaga nilai tetap teks. */
function ensureSheet_(ss, name) {
  let sh = ss.getSheetByName(name);
  if (sh || !HEAD[name]) return sh;
  sh = ss.insertSheet(name);
  sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}
function cell_(v, k) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return Utilities.formatDate(v, CFG.TZ, (k === 'date' || k === 'end' || k === 'start') ? 'yyyy-MM-dd' : k === 'value' ? 'HH:mm' : "yyyy-MM-dd'T'HH:mm:ssXXX");
  let x = String(v);
  if (x.charAt(0) === "'") x = x.slice(1);
  if ((k === 'code') && /^\d{1,9}$/.test(x)) x = ('0000000000' + x).slice(-10);
  return x;
}
/** Tulis data tanpa setNumberFormat (ditolak pada kolom bertipe/tabel). Sel yang belum berformat teks dan berisi
 *  nilai yang bisa diubah otomatis oleh Sheets (angka, tanggal, kode berawalan 0) diberi tanda ' supaya tetap teks. */
function put_(rg, rows) {
  let f = null;
  try { f = rg.getNumberFormats(); } catch (e) {}
  return rg.setValues(rows.map(function (r, i) {
    return r.map(function (v, j) {
      const isText = f && f[i] && f[i][j] === '@';
      return (!isText && typeof v === 'string' && v !== '' && /^(\s*[=+\-@]|[\d\s.,\/:%+\-]+$|true$|false$)/i.test(v)) ? "'" + v : v;
    });
  }));
}
function rows_(name) {
  const sh = sheet_(name);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const h = HEAD[name];
  return sh.getRange(2, 1, n - 1, h.length).getValues().map(function (r, i) {
    const o = { _row: i + 2 };
    h.forEach(function (k, j) { o[k] = cell_(r[j], k); });
    return o;
  });
}
function settings_(fresh) {
  const cache = CacheService.getScriptCache();
  if (!fresh) { try { const hit = cache.get('settings'); if (hit) return JSON.parse(hit); } catch (e) {} }
  const o = {};
  try { rows_('Settings').forEach(function (r) { if (r.key) o[r.key] = r.value; }); } catch (e) {}
  if (Object.keys(o).length) { try { cache.put('settings', JSON.stringify(o), 120); } catch (e) {} } // jangan simpan hasil baca yang gagal
  return o;
}
function rootFolder_() { return DriveApp.getFolderById(CFG.FOLDER_ID); }
/** Cari/buat subfolder. ID folder disimpan di cache supaya tidak mencari ulang di Drive setiap foto. */
function folder_(parent, name) {
  const cache = CacheService.getScriptCache();
  const key = 'f_' + Utilities.base64EncodeWebSafe(parent.getId() + '/' + name).slice(0, 240);
  const id = cache.get(key);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const it = parent.getFoldersByName(name);
  const f = it.hasNext() ? it.next() : parent.createFolder(name);
  try { cache.put(key, f.getId(), 21600); } catch (e) {}
  return f;
}
function dateFolder_(date) { return folder_(rootFolder_(), date + ' - Tarikan PHJ'); }
function today_() { return Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM-dd'); }
function nowIso_() { return Utilities.formatDate(new Date(), CFG.TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"); }
function weekStart_(d) {
  const p = d.split('-').map(Number);
  const x = new Date(Date.UTC(p[0], p[1] - 1, p[2]));
  const w = (x.getUTCDay() + 6) % 7;
  x.setUTCDate(x.getUTCDate() - w);
  return x.toISOString().slice(0, 10);
}
function checkAuth_(auth, roles) {
  if (!auth || !auth.role || !auth.pin) throw new Error('Silakan masuk dulu (nama, peran, PIN).');
  let s = settings_();
  if (String(s['PIN_' + auth.role] || '') !== String(auth.pin)) s = settings_(true); // PIN mungkin baru diubah di sheet
  if (String(s['PIN_' + auth.role] || '') !== String(auth.pin)) throw new Error('PIN salah untuk peran ' + (ROLES[auth.role] || auth.role) + '.');
  if (roles && roles.indexOf(auth.role) < 0) throw new Error('Peran ' + ROLES[auth.role] + ' tidak boleh melakukan ini.');
  if (!String(auth.name || '').trim()) throw new Error('Isi nama Anda.');
  return String(auth.name).trim().slice(0, 40);
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ====== API (dipanggil dari halaman) ======
/** kind: 'phj' (default, perubahan harga jual) atau 'pop' (update POP promosi). */
function tarikanList_(kind) {
  return rows_(K_(kind).tar).map(function (r) {
    const o = { date: r.date, count: Number(r.count), cats: JSON.parse(r.cats || '[]'), by: r.by, at: r.at, archived: r.archived, archiveUrl: r.archiveUrl };
    if (kind === 'pop') { o.total = Number(r.total || 0); o.pasang = Number(r.pasang || 0); o.copot = Number(r.copot || 0); }
    return o;
  }).sort(function (a, b) { return a.date < b.date ? 1 : -1; });
}
function boot(kind) {
  kind = kind === 'pop' ? 'pop' : 'phj';
  const s = settings_();
  const dates = tarikanList_(kind);
  const other = tarikanList_(kind === 'pop' ? 'phj' : 'pop');
  const kinds = {};
  kinds[kind] = dates[0] ? { date: dates[0].date, count: dates[0].count } : null;
  kinds[kind === 'pop' ? 'phj' : 'pop'] = other[0] ? { date: other[0].date, count: other[0].count } : null;
  return {
    store: CFG.STORE,
    set: { jam: s.jam || '08:00', mod: Number(s.mod || 10), sm: Number(s.sm || 50) },
    dates: dates,
    kind: kind,
    kinds: kinds, // tanda server sudah mendukung laporan POP
    stok: stokInfo_(), // tanda server sudah mendukung tanda stok 0 otomatis
    today: today_()
  };
}

function login(auth) { checkAuth_(auth); return { ok: true }; }

function getDay(date, kind) {
  const w = weekStart_(date);
  const wk = weekItems_(w, kind);
  return { items: wk.items, checks: weekChecks_(w, 0, false, kind), samples: samples_(date, w, kind), week: w, dates: wk.dates, ver: dataVer_(), now: Date.now() };
}

/** Satu panggilan saat aplikasi dibuka: daftar tarikan + data minggu tanggal terpilih (dulu boot lalu getDay). */
function init(date, kind) {
  const b = boot(kind);
  const d = date && b.dates.some(function (x) { return x.date === date; }) ? date : (b.dates[0] ? b.dates[0].date : '');
  b.date = d;
  b.day = d ? getDay(d, b.kind) : null;
  b.now = Date.now();
  return b;
}

/** Refresh berkala yang ringan: kalau data tarikan tidak berubah (ver sama), hanya hasil cek yang berubah
 *  sejak `since` (ms) dan daftar sampling yang dikirim. Kalau berubah, kirim ulang semuanya seperti init. */
function sync(date, ver, since, kind) {
  if (!date || String(ver) !== String(dataVer_())) { const b = init(date, kind); b.full = true; return b; }
  const w = weekStart_(date);
  const now = Date.now();
  return { full: false, ver: dataVer_(), now: now, checks: weekChecks_(w, Number(since) ? Number(since) - 120000 : 0, true, kind), samples: samples_(date, w, kind) };
}

// ====== DATA MINGGUAN (dengan cache) ======
/** Versi data tarikan. Naik setiap tarikan diupload, diarsip, dirapikan, atau direset; dipakai sebagai kunci cache. */
function dataVer_() { return PropertiesService.getScriptProperties().getProperty('DATA_VER') || '1'; }
function bumpVer_() { PropertiesService.getScriptProperties().setProperty('DATA_VER', String(Date.now())); }

/** Item PHJ satu minggu. Disimpan di CacheService (dipecah per 90 KB) supaya sheet Items tidak dibaca di setiap panggilan. */
function weekItems_(w, kind) {
  const K = K_(kind), pop = K === KINDS.pop;
  const cache = CacheService.getScriptCache();
  const key = 'wk_' + (pop ? 'pop_' : '') + dataVer_() + '_' + w;
  try {
    const n = Number(cache.get(key + '_n') || 0);
    if (n) {
      const keys = []; for (let i = 0; i < n; i++) keys.push(key + '_' + i);
      const got = cache.getAll(keys);
      if (keys.every(function (k) { return got[k] != null; })) return JSON.parse(keys.map(function (k) { return got[k]; }).join(''));
    }
  } catch (e) {}
  const dates = {};
  rows_(K.tar).forEach(function (r) { if (r.date && weekStart_(r.date) === w) dates[r.date] = 1; });
  const items = Object.keys(dates).length ? rows_(K.items).filter(function (r) { return dates[r.date]; }).map(function (r) {
    const a = [r.date, r.code, r.barcode, r.cat, r.desc, r.uom, Number(r.old), Number(r.new), r.end, r.mb || ''];
    if (pop) a.push(r.disc, r.start, Number(r.stok || 0), r.jenis || 'pasang', r.promoNo);
    return a;
  }) : [];
  const out = { items: items, dates: Object.keys(dates) };
  try {
    const js = JSON.stringify(out), parts = {}; let n = 0;
    for (let i = 0; i < js.length; i += 90000) parts[key + '_' + (n++)] = js.slice(i, i + 90000);
    parts[key + '_n'] = String(n);
    if (n <= 80) cache.putAll(parts, 21600);
  } catch (e) {}
  return out;
}
/** Hasil cek satu minggu. sinceMs > 0: hanya yang berubah sejak itu (termasuk pembatalan X, supaya HP ikut menghapus). */
function weekChecks_(w, sinceMs, withX, kind) {
  return rows_(K_(kind).checks).filter(function (r) {
    if (r.week !== w) return false;
    if (!withX && r.r === 'X') return false;
    if (sinceMs) { const t = Date.parse(r.t); if (!(t >= sinceMs)) return false; }
    return true;
  }).map(function (r) {
    return { date: r.date, role: r.role, code: r.code, r: r.r, p: r.prices ? r.prices.split('/').map(Number) : [], ph: r.photoId, by: r.by, t: r.t, n: r.note, lama: r.lama === '1' };
  });
}
/** Sampel POP disimpan di sheet Samples dengan awalan P (PMOD_/PSM_), tapi dikirim ke aplikasi tanpa awalan. */
function samples_(date, w, kind) {
  const p = K_(kind).smp;
  const smp = {};
  rows_('Samples').forEach(function (r) {
    if (r.id === p + 'MOD_' + date || r.id === p + 'SM_' + w) smp[r.id.slice(p.length)] ={ keys: JSON.parse(r.keys || '[]'), dates: JSON.parse(r.dates || '[]'), pct: Number(r.pct), by: r.by, at: r.at };
  });
  return smp;
}

function uploadTarikan(auth, data) {
  const name = checkAuth_(auth, ['TL', 'MOD', 'SM']);
  // nihil = "Tidak ada PHJ hari ini": tarikan tetap dicatat dengan 0 item supaya tercatat di rekap/laporan.
  if (!data || !/^\d{4}-\d{2}-\d{2}$/.test(data.period) || !data.rows || (!data.rows.length && !data.nihil)) throw new Error('Data tarikan tidak valid.');
  const rows_n = data.rows.length;
  const out = withLock_(function () {
    const date = data.period;
    // hapus item lama tanggal ini
    const sh = sheet_('Items');
    sh.getRange(1, 1, 1, HEAD.Items.length).setValues([HEAD.Items]).setFontWeight('bold');
    const allItems = rows_('Items');
    const keep = allItems.filter(function (r) { return r.date !== date; });
    const tar = sheet_('Tarikan');
    const old = rows_('Tarikan').filter(function (r) { return r.date === date; })[0];
    if (!rows_n && old && Number(old.count) > 0) throw new Error('Tarikan PHJ ' + date + ' sudah berisi ' + old.count + ' item, tidak bisa ditandai nihil.');
    const cats = old ? JSON.parse(old.cats || '[]') : [];
    const rows = data.rows.map(function (r) {
      if (cats.indexOf(r[2]) < 0) cats.push(r[2]);
      return [date, String(r[0]), String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5]), String(r[6]), String(r[7] || ''), String(r[8] || '')];
    });
    if (keep.length !== allItems.length) {
      const all = keep.map(function (r) { return HEAD.Items.map(function (k) { return r[k]; }); }).concat(rows);
      sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), HEAD.Items.length).clearContent();
      if (all.length) put_(sh.getRange(2, 1, all.length, HEAD.Items.length), all);
    } else if (rows.length) {
      const r0 = sh.getLastRow() + 1; put_(sh.getRange(r0, 1, rows.length, HEAD.Items.length), rows);
    }
    const rec = [date, String(rows.length), JSON.stringify(cats), String(data.site || ''), name, nowIso_(), old ? old.archived : '', old ? old.archiveUrl : ''];
    if (old) put_(tar.getRange(old._row, 1, 1, rec.length), [rec]);
    else put_(tar.getRange(tar.getLastRow() + 1, 1, 1, rec.length), [rec]);
    bumpVer_();
    return { ok: true, date: date, count: rows.length };
  });
  // Laporan stok hari ini sudah diupload lebih dulu: langsung dipakai untuk tarikan ini. Gagal di sini tidak membatalkan tarikan.
  if (rows_n) { try { const m = stokInfo_(); if (m && m.date === today_()) out.stok = terapkanStok_(m, readSnap_(m.id)); } catch (e) {} }
  return out;
}

// ====== STOK 0 OTOMATIS (laporan "Stock Qty and Value") ======
const STOK_BY = 'Otomatis (stok sistem)';
const STOK_MIN = 3000;    // laporan lengkap berisi +-11.000 item; kurang dari ini dianggap laporan sebagian
const STOK_MIN_KAT = 50;  // kategori (2 digit pertama item code) dengan item berstok kurang dari ini tidak ditandai otomatis
/** { date, t, n, id } laporan stok terakhir, atau null. */
function stokInfo_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('STOK') || 'null'); } catch (e) { return null; }
}
/**
 * data = { date:'yyyy-mm-dd', t:'yyyy-mm-dd HH:mm', ada:[item code dengan stok > 0], minus:[item code dengan stok < 0] }
 * Item PHJ yang stoknya 0 atau tidak tercantum di laporan ditandai "Tidak ada stok" atas nama STOK_BY.
 * Stok minus tidak ditandai: barangnya bisa saja masih ada, jadi tetap dicek TL.
 */
function uploadStok(auth, data) {
  checkAuth_(auth, ['TL', 'MOD', 'SM']);
  if (!data || !/^\d{4}-\d{2}-\d{2}$/.test(data.date) || !Array.isArray(data.ada) || !Array.isArray(data.minus)) throw new Error('Data stok tidak valid.');
  if (data.date !== today_()) throw new Error('Laporan stok bertanggal ' + data.date + '. Pakai laporan stok hari ini (' + today_() + ').');
  if (data.ada.length < STOK_MIN) throw new Error('Laporan stok hanya berisi ' + data.ada.length + ' item berstok. Tarik ulang untuk semua kategori.');
  const snap = { ada: data.ada.map(String), minus: data.minus.map(String) };
  const old = stokInfo_();
  const id = snapFolder_().createFile(Utilities.gzip(Utilities.newBlob(JSON.stringify(snap), 'application/json'), 'stok_' + data.date + '.json.gz')).getId();
  const meta = { date: data.date, t: String(data.t || data.date).slice(0, 16), n: snap.ada.length, id: id };
  PropertiesService.getScriptProperties().setProperty('STOK', JSON.stringify(meta));
  if (old && old.id) { try { DriveApp.getFileById(old.id).setTrashed(true); } catch (e) {} }
  const res = terapkanStok_(meta, snap);
  res.ok = true; res.date = meta.date; res.t = meta.t;
  return res;
}
/** Terapkan stok ke tarikan PHJ minggu ini. Item yang sudah pernah dicek atau dibatalkan petugas tidak disentuh. */
function terapkanStok_(meta, snap) {
  const ada = {}, minus = {}, kat = {};
  snap.ada.forEach(function (c) { ada[c] = 1; const k = c.slice(0, 2); kat[k] = (kat[k] || 0) + 1; });
  snap.minus.forEach(function (c) { minus[c] = 1; });
  const w = weekStart_(meta.date);
  return withLock_(function () {
    const items = weekItems_(w, 'phj').items.filter(function (r) { return r[0] <= meta.date; });
    const manual = {}, auto = {};
    rows_('Checks').forEach(function (r) {
      if (r.week !== w) return;
      const k = r.date + '|' + r.code;
      if (r.by === STOK_BY) auto[k] = r; else manual[k] = 1;
    });
    const sh = sheet_('Checks'), t = nowIso_(), baru = [];
    const p = meta.t.split(/[-T ]/), note = 'Stok 0 di sistem per ' + p[2] + '/' + p[1] + (p[3] ? ' ' + p[3] : '');
    const out = { ditandai: 0, dibuka: 0, minus: 0, dilewati: 0, sisa: 0 };
    items.forEach(function (it) {
      const code = String(it[1]), k = it[0] + '|' + code, a = auto[k];
      if (manual[k]) return;
      const rec = function (r) { return [it[0] + '|TL|' + code, it[0], w, 'TL', code, r, '', '', STOK_BY, t, r === 'N' ? note : '', '']; };
      const tulis = function (r) { put_(sh.getRange(a._row, 1, 1, HEAD.Checks.length), [rec(r)]); };
      if (!ada[code] && !minus[code] && (kat[code.slice(0, 2)] || 0) >= STOK_MIN_KAT) {
        if (!a) baru.push(rec('N')); else if (a.r !== 'N') tulis('N'); else return;
        out.ditandai++; return;
      }
      if (minus[code]) out.minus++; else if (!ada[code]) out.dilewati++;
      if (a && a.r === 'N') { tulis('X'); out.dibuka++; } // stok sudah masuk: kembali jadi tugas TL
      out.sisa++;
    });
    if (baru.length) put_(sh.getRange(sh.getLastRow() + 1, 1, baru.length, HEAD.Checks.length), baru);
    return out;
  });
}

// ====== LAPORAN POP (Report Promosi Discount) ======
/**
 * data = { date:'yyyy-mm-dd', keys:[kunci semua baris promo aktif], rows:[[code, cat, desc, mb, harga, disc, net, start, end, promoNo, promoName, stok, kunci], ...] }
 * rows hanya berisi item (bukan brand) dengan stok > 0. Kunci = code|promoNo|net, dibuat di aplikasi.
 * Tugas pasang POP = baris yang kuncinya belum ada di tarikan promosi sebelumnya (promo baru atau harga promo berubah).
 * Tugas copot POP  = item yang kemarin ada promonya (dan ada stok) tapi hari ini tidak ada lagi di file promosi.
 * Tarikan promosi pertama (belum ada pembanding): promo yang mulai 2 hari terakhir.
 * Isi file disimpan sebagai snapshot (gzip) di folder _promo untuk pembanding hari berikutnya.
 */
function uploadPromo(auth, data) {
  const name = checkAuth_(auth, ['TL', 'MOD', 'SM']);
  if (!data || !/^\d{4}-\d{2}-\d{2}$/.test(data.date) || !Array.isArray(data.keys) || !data.keys.length || !Array.isArray(data.rows)) throw new Error('Data promosi tidak valid.');
  const date = data.date, K = KINDS.pop;
  const tarRows = rows_(K.tar);
  const old = tarRows.filter(function (r) { return r.date === date; })[0];
  // Daftar snapshot disimpan di Script Properties (bukan hanya di sheet), supaya pembanding tetap ada walau PopTarikan minggu lalu sudah dipindah oleh reset Senin.
  const snaps = snapList_();
  const prevDate = Object.keys(snaps).filter(function (d) { return d < date; }).sort().pop();
  const prev = prevDate ? { date: prevDate, snap: snaps[prevDate] } : null;
  let prevSnap = null;
  if (prev) { try { prevSnap = readSnap_(prev.snap); } catch (e) { prevSnap = null; } }
  const snapId = writeSnap_(date, { keys: data.keys, rows: data.rows }, snaps[date] || (old && old.snap));
  snaps[date] = snapId;
  const ds = Object.keys(snaps).sort();
  while (ds.length > 14) delete snaps[ds.shift()];
  PropertiesService.getScriptProperties().setProperty('PROMO_SNAPS', JSON.stringify(snaps));
  let pasang, copot = [];
  if (prevSnap) {
    const pk = {}; prevSnap.keys.forEach(function (k) { pk[k] = 1; });
    pasang = data.rows.filter(function (r) { return !pk[r[12]]; });
    const today = {}; data.keys.forEach(function (k) { today[String(k).split('|')[0]] = 1; });
    copot = (prevSnap.rows || []).filter(function (r) { return !today[r[0]]; });
  } else {
    const from = addDays_(date, -2);
    pasang = data.rows.filter(function (r) { return r[7] >= from && r[7] <= date; });
  }
  const toRow = function (r, jenis) {
    // date, code, barcode, cat, desc, uom(=nama promo), old(=harga normal), new(=harga promo), end, mb, disc, start, stok, jenis, promoNo
    return [date, String(r[0]), '', String(r[1]), String(r[2]), String(r[10] || ''), String(Math.round(Number(r[4]) || 0)), String(Math.round(Number(r[6]) || 0)),
      String(r[8] || ''), String(r[3] || ''), String(r[5] || ''), String(r[7] || ''), String(r[11] || 0), jenis, String(r[9] || '')];
  };
  const rows = pasang.map(function (r) { return toRow(r, 'pasang'); }).concat(copot.map(function (r) { return toRow(r, 'copot'); }));
  return withLock_(function () {
    const sh = sheet_(K.items);
    const allItems = rows_(K.items);
    const keep = allItems.filter(function (r) { return r.date !== date; });
    if (keep.length !== allItems.length) {
      const all = keep.map(function (r) { return HEAD.PopItems.map(function (k) { return r[k]; }); }).concat(rows);
      sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), HEAD.PopItems.length).clearContent();
      if (all.length) put_(sh.getRange(2, 1, all.length, HEAD.PopItems.length), all);
    } else if (rows.length) {
      put_(sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.PopItems.length), rows);
    }
    const cats = []; rows.forEach(function (r) { if (cats.indexOf(r[3]) < 0) cats.push(r[3]); });
    const tar = sheet_(K.tar);
    const rec = [date, String(rows.length), JSON.stringify(cats), '', name, nowIso_(), old ? old.archived : '', old ? old.archiveUrl : '',
      String(data.keys.length), snapId, String(pasang.length), String(copot.length)];
    const cur = rows_(K.tar).filter(function (r) { return r.date === date; })[0];
    if (cur) put_(tar.getRange(cur._row, 1, 1, rec.length), [rec]);
    else put_(tar.getRange(tar.getLastRow() + 1, 1, 1, rec.length), [rec]);
    bumpVer_();
    return { ok: true, date: date, count: rows.length, pasang: pasang.length, copot: copot.length, total: data.keys.length, banding: prevSnap ? prev.date : '' };
  });
}
function addDays_(d, n) {
  const p = d.split('-').map(Number);
  const x = new Date(Date.UTC(p[0], p[1] - 1, p[2] + n));
  return x.toISOString().slice(0, 10);
}
function snapList_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('PROMO_SNAPS') || '{}') || {}; } catch (e) { return {}; }
}
function snapFolder_() { return folder_(rootFolder_(), '_promo'); }
function writeSnap_(date, obj, oldId) {
  if (oldId) { try { DriveApp.getFileById(oldId).setTrashed(true); } catch (e) {} }
  const gz = Utilities.gzip(Utilities.newBlob(JSON.stringify(obj), 'application/json'), 'promo_' + date + '.json.gz');
  return snapFolder_().createFile(gz).getId();
}
function readSnap_(id) {
  const b = DriveApp.getFileById(id).getBlob().setContentType('application/x-gzip');
  return JSON.parse(Utilities.ungzip(b).getDataAsString());
}

/** Simpan foto ke Drive (folder _masuk) lalu baca teksnya dengan OCR Google Drive. */
function readTag(auth, dataUrl, hint) {
  const name = checkAuth_(auth);
  const m = String(dataUrl || '').match(/^data:(image\/[a-z]+);base64,(.+)$/);
  if (!m) throw new Error('Foto tidak valid.');
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], 'foto_' + Date.now() + '.jpg');
  const inbox = folder_(rootFolder_(), '_masuk');
  const file = inbox.createFile(blob);
  let text = '', ocrError = '';
  try {
    const doc = Drive.Files.create({ name: 'ocr_tmp_' + file.getId(), mimeType: 'application/vnd.google-apps.document', parents: [inbox.getId()] }, blob, { ocrLanguage: 'id' });
    text = DocumentApp.openById(doc.id).getBody().getText();
    // dokumen OCR sementara dibiarkan di _masuk; dailyArchive membersihkannya (lebih cepat daripada menghapus di sini)
  } catch (e) { ocrError = String(e.message || e); }
  const out = { photoId: file.getId(), text: text, ocrError: ocrError, saved: null };
  // Jalur cepat: kalau harga sistem ada di label, langsung simpan "Sesuai" di permintaan yang sama.
  try {
    const it = !ocrError && autoMatch_(text, hintItems_(hint));
    if (it) out.saved = saveCheck(auth, { date: it[0], code: it[1], r: 'S', prices: ocrPrices_(text).slice(0, 6), note: '', photoId: file.getId(), kind: hint && hint.kind });
  } catch (e) { out.saved = null; }
  return out;
}
/** Aplikasi versi baru tidak lagi mengirim ribuan item di setiap foto: cukup {date, scope}. Server mengambil
 *  daftar item dari cache mingguan. Hint lama (berisi items) tetap diterima. */
function hintItems_(hint) {
  if (!hint || !hint.auto) return hint;
  if (Array.isArray(hint.items) && hint.items.length) return hint;
  if (!hint.date || !/^\d{4}-\d{2}-\d{2}$/.test(hint.date)) return null;
  const all = weekItems_(weekStart_(hint.date), hint.kind).items;
  const items = all.filter(function (r) { return (hint.scope === 'week' || r[0] === hint.date) && r[13] !== 'copot'; }).map(function (r) { return [r[0], r[1], r[2] || '', r[7]]; });
  return { auto: true, preset: false, items: items, fromServer: true, kind: hint.kind, tol: hint.tol };
}
/** Sama dengan parseOCR di aplikasi: kode item 10 digit, barcode 13 digit, dan angka harga. */
function ocrCodes_(t, n) { const out = []; const re = new RegExp('(^|\\D)(\\d{' + n + '})(?!\\d)', 'g'); let m; while ((m = re.exec(t))) out.push(m[2]); return out; }
function ocrPrices_(t) {
  const codes = ocrCodes_(t, 10), bcs = ocrCodes_(t, 13), ps = [];
  const re = /(^|[^\d.,])(\d{1,3}(?:[.,]\d{3})+|\d{4,8})(?:[.,]\d{2})?(?!\d)/g; let m;
  while ((m = re.exec(t))) {
    const dg = m[2].replace(/[.,]/g, ''), n = +dg;
    if (n >= 1000 && n <= 200000000 && !codes.some(function (c) { return c.indexOf(dg) >= 0; }) && !bcs.some(function (c) { return c.indexOf(dg) >= 0; }) && ps.indexOf(n) < 0) ps.push(n);
  }
  return ps;
}
/** hint = { auto:true, preset:bool, items:[[date, code, barcode, hargaBaru], ...] } dari aplikasi. */
function autoMatch_(text, hint) {
  if (!hint || !hint.auto || !Array.isArray(hint.items) || !hint.items.length || String(text).trim().length <= 3) return null;
  const strip = function (s) { return String(s || '').replace(/^0+/, ''); };
  const codes = ocrCodes_(text, 10), bcs = ocrCodes_(text, 13), prices = ocrPrices_(text);
  let it = null;
  if (hint.preset || (hint.items.length === 1 && !hint.fromServer)) { // 1 item dari aplikasi = sudah dikenali (barcode/dipilih)
    it = hint.items[0];
    if (hint.preset && codes.length && !codes.some(function (c) { return strip(c) === strip(it[1]); })) return null;
  } else {
    for (let i = 0; i < codes.length && !it; i++) it = hint.items.find(function (x) { return strip(x[1]) === strip(codes[i]); }) || null;
    if (!it && bcs.length) it = hint.items.find(function (x) { return x[2] && x[2] === bcs[0]; }) || null;
  }
  // POP: harga promo (net) dari sistem bisa berkoma (mis. 816.599,3); toleransi pembulatan dari aplikasi (hint.tol, maks Rp1.000).
  const tol = Math.min(1000, Math.max(0, Number(hint.tol) || 0));
  if (!it || !prices.some(function (p) { return Math.abs(p - Number(it[3])) <= tol; })) return null;
  return it;
}

function discardPhoto(auth, id) {
  checkAuth_(auth);
  try {
    const f = DriveApp.getFileById(id);
    const p = f.getParents();
    if (p.hasNext() && p.next().getName() === '_masuk') f.setTrashed(true);
  } catch (e) {}
  return { ok: true };
}

function getPhoto(auth, id) {
  checkAuth_(auth);
  const f = DriveApp.getFileById(id);
  let b = null;
  try { b = f.getThumbnail(); } catch (e) {}
  if (!b || b.getBytes().length < 2000) b = f.getBlob();
  return 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
}

function saveCheck(auth, o) {
  const name = checkAuth_(auth);
  const role = auth.role;
  if (!o || !/^\d{4}-\d{2}-\d{2}$/.test(o.date) || !o.code || ['S', 'T', 'N', 'X'].indexOf(o.r) < 0) throw new Error('Data hasil tidak valid.');
  const K = K_(o.kind);
  let photoId = '';
  if (o.photoId) {
    try {
      const f = DriveApp.getFileById(o.photoId);
      const fo = folder_(dateFolder_(o.date), K.foto);
      f.moveTo(fo);
      f.setName((K.smp ? 'POP_' : '') + role + '_' + o.code + '_' + (o.r === 'S' ? 'sesuai' : 'tidak-sesuai') + '_' + Utilities.formatDate(new Date(), CFG.TZ, 'HHmmss') + '.jpg');
      photoId = f.getId();
    } catch (e) { photoId = ''; }
  }
  const t = nowIso_();
  const rec = [o.date + '|' + role + '|' + o.code, o.date, weekStart_(o.date), role, String(o.code), o.r,
    (o.prices || []).slice(0, 6).join('/'), photoId, name, t, String(o.note || '').slice(0, 200), o.lama ? '1' : ''];
  withLock_(function () {
    const sh = sheet_(K.checks);
    const n = sh.getLastRow();
    let row = 0;
    if (n > 1) {
      const hit = sh.getRange(2, 1, n - 1, 1).createTextFinder(rec[0]).matchEntireCell(true).findNext();
      if (hit) row = hit.getRow();
    }
    if (row) put_(sh.getRange(row, 1, 1, rec.length), [rec]);
    else put_(sh.getRange(n + 1, 1, 1, rec.length), [rec]);
  });
  return { date: o.date, role: role, code: String(o.code), r: o.r, p: o.prices || [], ph: photoId, by: name, t: t, n: rec[10], lama: !!o.lama };
}

function makeSample(auth, role, date, kind) {
  const name = checkAuth_(auth, role === 'MOD' ? ['MOD', 'SM'] : ['SM']);
  // Data minggu dibaca DI LUAR lock supaya simpan foto dari HP lain tidak ikut menunggu.
  const s = settings_();
  const w = weekStart_(date);
  const id = K_(kind).smp + (role === 'MOD' ? 'MOD_' + date : 'SM_' + w);
  const pct = Number(role === 'MOD' ? (s.mod || 10) : (s.sm || 50));
  const day = getDay(date, kind);
  if (kind === 'pop') day.items = day.items.filter(function (r) { return r[13] !== 'copot'; }); // POP yang dicopot tidak disampling
  return withLock_(function () {
    const ns = {};
    weekChecks_(w, 0, false, kind).forEach(function (c) { if (c.r === 'N') ns[c.date + '|' + c.code] = 1; }); // dibaca ulang di dalam lock: tanda tidak ada stok terbaru ikut
    const sh = sheet_('Samples');
    const ex = rows_('Samples').filter(function (r) { return r.id === id; })[0];
    const prevKeys = ex ? JSON.parse(ex.keys || '[]') : [];
    const prevDates = ex ? JSON.parse(ex.dates || '[]') : [];
    if (ex && role === 'MOD') return { id: id, keys: prevKeys };
    const poolDates = role === 'MOD' ? [date] : day.dates.filter(function (d) { return prevDates.indexOf(d) < 0; });
    const pool = day.items.filter(function (r) { return poolDates.indexOf(r[0]) >= 0 && !ns[r[0] + '|' + r[1]]; });
    const by = {};
    pool.forEach(function (r) { (by[r[3]] = by[r[3]] || []).push(r[0] + '|' + r[1]); });
    const picked = [];
    Object.keys(by).forEach(function (c) {
      const a = by[c];
      for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = a[i]; a[i] = a[j]; a[j] = t; }
      Array.prototype.push.apply(picked, a.slice(0, Math.max(1, Math.ceil(a.length * pct / 100))));
    });
    const keys = prevKeys.concat(picked);
    const dates = prevDates.concat(poolDates.filter(function (d) { return prevDates.indexOf(d) < 0; }));
    const rec = [id, JSON.stringify(keys), JSON.stringify(dates), String(pct), name, nowIso_()];
    if (ex) put_(sh.getRange(ex._row, 1, 1, rec.length), [rec]);
    else put_(sh.getRange(sh.getLastRow() + 1, 1, 1, rec.length), [rec]);
    return { id: id, keys: keys, added: picked.length };
  });
}

function saveSettings(auth, o) {
  checkAuth_(auth, ['SM']);
  const sh = sheet_('Settings');
  const map = { jam: /^\d{2}:\d{2}$/.test(o.jam) ? o.jam : '08:00', mod: String(Math.min(100, Math.max(1, Number(o.mod) || 10))), sm: String(Math.min(100, Math.max(1, Number(o.sm) || 50))) };
  rows_('Settings').forEach(function (r) { if (r.key in map) sh.getRange(r._row, 2).setValue(map[r.key]); });
  try { CacheService.getScriptCache().remove('settings'); } catch (e) {}
  return boot().set;
}

/** Laporan PDF untuk diunduh (dan disimpan ke folder tanggal di Drive). */
function getReport(auth, date, kind) {
  checkAuth_(auth);
  const r = makeReport_(date, kind);
  return { name: r.pdf.getName(), b64: Utilities.base64Encode(r.pdf.getBlob().getBytes()), folderUrl: r.folder.getUrl() };
}

function archiveNow(auth) {
  checkAuth_(auth, ['SM']);
  return dailyArchive();
}

// ====== ARSIP H+1 (trigger harian jam 06:00) ======
function dailyArchive() {
  const t0 = Date.now();
  const BUDGET = 4.5 * 60000; // batas Apps Script 6 menit; sisakan waktu untuk merapikan
  const today = today_();
  let n = 0, sisa = 0;
  ['phj', 'pop'].forEach(function (kind) {
    const tar = sheet_(K_(kind).tar);
    rows_(K_(kind).tar).forEach(function (r) {
      if (r.date < today && !r.archived) {
        if (Date.now() - t0 > BUDGET) { sisa++; return; }
        const res = makeReport_(r.date, kind);
        tar.getRange(r._row, 7, 1, 2).setValues([[nowIso_(), res.folder.getUrl()]]);
        n++;
      }
    });
  });
  if (sisa) {
    // Lanjutkan sisanya 2 menit lagi di eksekusi baru, supaya tidak terpotong batas 6 menit.
    try {
      if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'lanjutArsip'; }))
        ScriptApp.newTrigger('lanjutArsip').timeBased().after(2 * 60000).create();
    } catch (e) {}
    if (n) bumpVer_();
    return { archived: n, sisa: sisa };
  }
  if (n) bumpVer_(); // status arsip di daftar tarikan ikut diperbarui di HP
  prune_();
  try {
    const inbox = folder_(rootFolder_(), '_masuk');
    const old = new Date(Date.now() - 2 * 86400000);
    const it = inbox.getFiles();
    while (it.hasNext()) { const f = it.next(); if (f.getDateCreated() < old) f.setTrashed(true); }
  } catch (e) {}
  try { // snapshot promosi cukup disimpan 14 hari (hanya dipakai sebagai pembanding hari berikutnya)
    const lama = new Date(Date.now() - 14 * 86400000);
    const it2 = snapFolder_().getFiles();
    while (it2.hasNext()) { const f = it2.next(); if (f.getDateCreated() < lama) f.setTrashed(true); }
  } catch (e) {}
  return { archived: n, sisa: 0 };
}
/** Dipanggil otomatis oleh dailyArchive kalau masih ada laporan yang belum sempat dibuat. */
function lanjutArsip() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'lanjutArsip') ScriptApp.deleteTrigger(t); });
  dailyArchive();
}

/** Jalankan SEKALI dari editor setelah memasang versi ini: jadwal arsip harian 04:00 dan reset Senin 05:00 WIB,
 *  supaya tidak bertabrakan dengan rekap email jam 06:00. Tidak mengubah jadwal lain. */
function pasangJadwalOptimasi() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    const h = t.getHandlerFunction();
    if (h === 'dailyArchive' || h === 'weeklyReset' || h === 'lanjutArsip') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyArchive').timeBased().everyDays(1).atHour(4).inTimezone(CFG.TZ).create();
  ScriptApp.newTrigger('weeklyReset').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(5).inTimezone(CFG.TZ).create();
  Logger.log('Jadwal terpasang: arsip harian 04:00-05:00 WIB, reset mingguan Senin 05:00-06:00 WIB.');
}

// ====== RESET MINGGUAN (setiap Senin 05:00 WIB, lihat pasangJadwalOptimasi) ======
/** Jalankan SEKALI dari editor untuk memasang jadwal reset mingguan. */
function pasangJadwalReset() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'weeklyReset') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('weeklyReset').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(5).inTimezone(CFG.TZ).create();
  Logger.log('Jadwal reset mingguan terpasang: setiap Senin pukul 05:00-06:00 WIB.');
}

/**
 * Memindahkan data minggu-minggu sebelumnya (Tarikan, Items, Checks, Samples) dari database utama
 * ke spreadsheet "Arsip Database Sampling Price Tag PHJ" di folder arsip. Tidak ada data yang dihapus permanen.
 * Hanya tarikan yang laporan PDF/CSV-nya sudah dibuat yang dipindahkan.
 */
function weeklyReset() {
  dailyArchive(); // pastikan laporan semua tarikan sebelum hari ini sudah tersimpan di Drive
  const thisWeek = weekStart_(today_());
  return withLock_(function () {
    // move.phj / move.pop: tanggal tarikan minggu lalu yang laporannya sudah dibuat
    const move = { phj: {}, pop: {} };
    ['phj', 'pop'].forEach(function (kind) {
      rows_(K_(kind).tar).forEach(function (r) { if (r.date && weekStart_(r.date) < thisWeek && r.archived) move[kind][r.date] = 1; });
    });
    const nDates = Object.keys(move.phj).length + Object.keys(move.pop).length;
    const res = { minggu: thisWeek, tarikan: nDates, items: 0, checks: 0, samples: 0 };
    if (!nDates) { Logger.log('Reset mingguan: tidak ada data minggu lalu untuk dipindahkan.'); return res; }
    const arsip = arsipSS_();
    const byDate = function (kind) { return function (r) { return !!move[kind][r.date]; }; };
    const pick = {
      Tarikan: byDate('phj'), Items: byDate('phj'), Checks: byDate('phj'),
      PopTarikan: byDate('pop'), PopItems: byDate('pop'), PopChecks: byDate('pop'),
      Samples: function (r) {
        const m = String(r.id).match(/^(P?)(MOD|SM)_(\d{4}-\d{2}-\d{2})$/);
        if (!m) return false;
        return m[2] === 'MOD' ? !!move[m[1] ? 'pop' : 'phj'][m[3]] : m[3] < thisWeek;
      }
    };
    ['Items', 'Checks', 'Samples', 'Tarikan', 'PopItems', 'PopChecks', 'PopTarikan'].forEach(function (name) {
      const all = rows_(name);
      const out = all.filter(pick[name]);
      if (!out.length) return;
      const keep = all.filter(function (r) { return !pick[name](r); });
      const vals = function (list) { return list.map(function (r) { return HEAD[name].map(function (k) { return r[k]; }); }); };
      const dst = arsip.getSheetByName(name) || ensureSheet_(arsip, name);
      const r0 = dst.getLastRow() + 1;
      const rg = dst.getRange(r0, 1, out.length, HEAD[name].length);
      put_(rg, vals(out));
      const sh = sheet_(name);
      sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), HEAD[name].length).clearContent();
      if (keep.length) put_(sh.getRange(2, 1, keep.length, HEAD[name].length), vals(keep));
      const rk = { Tarikan: 'tarikanPHJ', PopTarikan: 'tarikanPOP', Items: 'items', PopItems: 'itemsPOP', Checks: 'checks', PopChecks: 'checksPOP', Samples: 'samples' }[name];
      res[rk] = out.length;
    });
    bumpVer_();
    Logger.log('Reset mingguan selesai: ' + JSON.stringify(res) + ' -> ' + arsip.getUrl());
    return res;
  });
}

/** Spreadsheet arsip (dibuat otomatis saat pertama kali reset). */
function arsipSS_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ARSIP_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('Arsip Database Sampling Price Tag PHJ');
  DriveApp.getFileById(ss.getId()).moveTo(rootFolder_());
  ss.setSpreadsheetTimeZone(CFG.TZ);
  Object.keys(HEAD).filter(function (n) { return n !== 'Settings'; }).forEach(function (name) {
    const sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
  });
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('Sheet 1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  props.setProperty('ARSIP_ID', ss.getId());
  return ss;
}

/** Pindahkan data lama keluar dari sheet utama supaya program tetap cepat. */
function prune_() {
  const cut = new Date(Date.now() - CFG.KEEP_DAYS * 86400000).toISOString().slice(0, 10);
  const archivedDates = { phj: {}, pop: {} };
  ['phj', 'pop'].forEach(function (kind) {
    rows_(K_(kind).tar).forEach(function (r) { if (r.archived && r.date < cut) archivedDates[kind][r.date] = 1; });
  });
  if (!Object.keys(archivedDates.phj).length && !Object.keys(archivedDates.pop).length) return;
  withLock_(function () {
    [['Items', 'phj'], ['Checks', 'phj'], ['PopItems', 'pop'], ['PopChecks', 'pop']].forEach(function (x) {
      const name = x[0], ad = archivedDates[x[1]];
      if (!Object.keys(ad).length) return;
      const sh = sheet_(name);
      const all = rows_(name);
      const keep = all.filter(function (r) { return !ad[r.date]; });
      if (keep.length === all.length) return;
      sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), HEAD[name].length).clearContent();
      if (keep.length) put_(sh.getRange(2, 1, keep.length, HEAD[name].length), keep.map(function (r) { return HEAD[name].map(function (k) { return r[k]; }); }));
    });
    bumpVer_();
  });
}

function makeReport_(date, kind) {
  kind = kind === 'pop' ? 'pop' : 'phj';
  const pop = kind === 'pop';
  const L_ = pop ? { judul: 'Laporan Monitoring &amp; Sampling Pemasangan POP Promosi', tag: 'POP', lama: 'Normal', baru: 'Promo', hs: 'Harga promo', hl: 'Harga di POP', pdf: 'Laporan_POP_', csv: 'Hasil_POP_' }
    : { judul: 'Laporan Monitoring &amp; Sampling Price Tag PHJ', tag: 'price tag', lama: 'Lama', baru: 'Baru', hs: 'Harga sistem', hl: 'Harga di label', pdf: 'Laporan_PriceTag_PHJ_', csv: 'Hasil_PriceTag_' };
  const s = settings_();
  const day = getDay(date, kind);
  const items = day.items.map(function (r) { return { date: r[0], code: r[1], bc: r[2], cat: r[3], desc: r[4], uom: r[5], old: r[6], nw: r[7], key: r[0] + '|' + r[1], jenis: r[13] || '', disc: r[10] || '' }; });
  const all = items.filter(function (i) { return i.date === date; });
  const C = { TL: {}, MOD: {}, SM: {} };
  day.checks.forEach(function (c) { C[c.role][c.date + '|' + c.code] = c; });
  const noStock = function (i) { for (const r of ['TL', 'MOD', 'SM']) { const c = C[r][i.key]; if (c && c.r === 'N') return r; } return null; };
  const st = function (i, role) { const c = C[role][i.key]; if (c) return c.r === 'S' ? 's' : c.r === 'N' ? 'n' : 't'; return noStock(i) ? 'n' : 'todo'; };
  const cnt = function (list, role) { const o = { s: 0, t: 0, n: 0, todo: 0 }; list.forEach(function (i) { o[st(i, role)]++; }); o.sel = list.length - o.todo; return o; };
  const jam = s.jam || '08:00';
  const late = function (c) { return c && c.r !== 'N' && c.t > date + 'T' + jam + ':59'; };
  const rp = function (n) { return 'Rp' + Number(n || 0).toLocaleString('id-ID'); };
  const e = function (x) { return String(x == null ? '' : x).replace(/[&<>"]/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]; }); };
  const fmtT = function (t) { return t ? t.slice(8, 10) + '/' + t.slice(5, 7) + ' ' + t.slice(11, 16) : ''; };
  const fd = function (d) { return d.slice(8, 10) + '/' + d.slice(5, 7) + '/' + d.slice(0, 4); };
  const hs = function (c) { return !c ? '-' : c.r === 'S' ? 'Sesuai' : c.r === 'N' ? 'Tidak ada stok' : 'Tidak sesuai'; };
  const pc = function (a, b) { return b ? Math.floor(a / b * 100) + '%' : '-'; };
  const byKey = {}; items.forEach(function (i) { byKey[i.key] = i; });
  const sm = day.samples['SM_' + day.week], md = day.samples['MOD_' + date];
  const mi = (md ? md.keys : []).map(function (k) { return byKey[k]; }).filter(Boolean);
  const si = (sm ? sm.keys : []).map(function (k) { return byKey[k]; }).filter(Boolean);
  const tl = cnt(all, 'TL'), mc = cnt(mi, 'MOD'), sc = cnt(si, 'SM');
  const target = Math.ceil(items.length * Number(s.sm || 50) / 100);
  const nLate = all.filter(function (i) { return late(C.TL[i.key]); }).length;
  const cats = all.map(function (i) { return i.cat; }).filter(function (c, k, a) { return a.indexOf(c) === k; }).sort();
  const finds = [];
  ['TL', 'MOD', 'SM'].forEach(function (role) { (role === 'SM' ? items : all).forEach(function (i) { const c = C[role][i.key]; if (c && c.r === 'T') finds.push({ role: role, i: i, c: c }); }); });
  const img = function (id) {
    if (!id) return '';
    try { const f = DriveApp.getFileById(id); let b = null; try { b = f.getThumbnail(); } catch (x) {} if (!b) b = f.getBlob(); return '<img src="data:image/jpeg;base64,' + Utilities.base64Encode(b.getBytes()) + '" style="width:90px">'; } catch (x) { return ''; }
  };
  const nsl = all.filter(noStock);
  const tmeta = rows_(K_(kind).tar).filter(function (r) { return r.date === date; })[0] || {};
  let h = '<html><head><meta charset="utf-8"><style>body{font-family:Arial,sans-serif;font-size:10px;color:#17191c}h1{font-size:17px;margin:0}h2{font-size:13px;margin:16px 0 6px}table{border-collapse:collapse;width:100%}th,td{border:1px solid #bbb;padding:3px 5px;text-align:left;vertical-align:top}th{background:#17191c;color:#fff}.r{text-align:right}.bad{color:#b3261e;font-weight:bold}.sig td{border:0;padding-top:50px}</style></head><body>';
  h += '<h1>' + L_.judul + '</h1><p>' + e(CFG.STORE) + ' | Tarikan ' + fd(date) + ' (' + all.length + ' item) | Minggu SM ' + fd(day.week) + ' | Batas pasang ' + e(jam) + ' | Dibuat ' + e(fmtT(nowIso_())) + '</p>';
  if (pop) h += '<p>Report Promosi Discount: ' + e(tmeta.total || '-') + ' promo aktif. Tugas: ' + e(tmeta.pasang || 0) + ' pasang POP (promo baru/berubah, stok ada) dan ' + e(tmeta.copot || 0) + ' copot POP (promo berakhir).</p>';
  else if (!all.length) h += '<p><b>Tidak ada update PHJ (nihil) pada tanggal ini.</b></p>';
  h += '<h2>Ringkasan</h2><table><tr><th>Pemeriksaan</th><th>Item</th><th>Selesai</th><th>Sesuai</th><th>Tidak sesuai</th><th>Tidak ada stok</th><th>Belum</th><th>Keterangan</th></tr>';
  h += '<tr><td>TL Commercial (semua item)</td><td class="r">' + all.length + '</td><td class="r">' + tl.sel + '</td><td class="r">' + tl.s + '</td><td class="r">' + tl.t + '</td><td class="r">' + tl.n + '</td><td class="r">' + tl.todo + '</td><td>' + nLate + ' difoto lewat jam buka</td></tr>';
  h += '<tr><td>MOD (sampling harian)</td><td class="r">' + mi.length + '</td><td class="r">' + mc.sel + '</td><td class="r">' + mc.s + '</td><td class="r">' + mc.t + '</td><td class="r">' + mc.n + '</td><td class="r">' + mc.todo + '</td><td>' + (md ? '' : 'Daftar sampling belum dibuat') + '</td></tr>';
  h += '<tr><td>Store Manager (sampling mingguan)</td><td class="r">' + si.length + '</td><td class="r">' + sc.sel + '</td><td class="r">' + sc.s + '</td><td class="r">' + sc.t + '</td><td class="r">' + sc.n + '</td><td class="r">' + sc.todo + '</td><td>Target ' + e(s.sm || 50) + '% = ' + target + ' dari ' + items.length + ' item minggu ini: ' + (sc.sel >= target && items.length ? 'TERCAPAI' : 'belum tercapai') + '</td></tr></table>';
  h += '<h2>Per kategori</h2><table><tr><th>Kategori</th><th>Item</th><th>Tdk ada stok</th><th>TL difoto</th><th>% selesai</th><th>TL tdk sesuai</th><th>MOD dicek</th></tr>';
  cats.forEach(function (c) { const its = all.filter(function (i) { return i.cat === c; }); const o = cnt(its, 'TL'); h += '<tr><td>' + e(c) + '</td><td class="r">' + its.length + '</td><td class="r">' + o.n + '</td><td class="r">' + (o.s + o.t) + '</td><td class="r">' + pc(o.s + o.t + o.n, its.length) + '</td><td class="r">' + o.t + '</td><td class="r">' + its.filter(function (i) { return C.MOD[i.key] && C.MOD[i.key].r !== 'N'; }).length + '</td></tr>'; });
  h += '</table><h2>Temuan tidak sesuai (' + finds.length + ')</h2>';
  if (finds.length) {
    h += '<table><tr><th>Foto</th><th>Pemeriksa</th><th>Item</th><th>' + L_.hs + '</th><th>' + L_.hl + '</th><th>Waktu</th><th>Catatan</th></tr>';
    finds.slice(0, 60).forEach(function (f) { h += '<tr><td>' + img(f.c.ph) + '</td><td>' + e(ROLES[f.role]) + '<br>' + e(f.c.by) + '</td><td>' + e(f.i.code) + '<br>' + e(f.i.desc) + '<br>' + e(f.i.cat) + '</td><td>' + rp(f.i.nw) + '<br>(' + L_.lama.toLowerCase() + ' ' + rp(f.i.old) + ')' + (f.i.jenis === 'copot' ? '<br>COPOT POP' : '') + '</td><td>' + e((f.c.p || []).map(rp).join(' / ') || '-') + '</td><td>' + e(fmtT(f.c.t)) + '</td><td>' + e(f.c.n) + '</td></tr>'; });
    h += '</table>';
  } else h += '<p>Tidak ada temuan.</p>';
  h += '<h2>Item tidak ada stok - tidak difoto (' + nsl.length + ')</h2>';
  if (nsl.length) { h += '<table><tr><th>Item code</th><th>Deskripsi</th><th>Kategori</th><th>Harga baru</th><th>Ditandai</th></tr>'; nsl.forEach(function (i) { const r = noStock(i); const c = C[r][i.key]; h += '<tr><td>' + e(i.code) + '</td><td>' + e(i.desc) + '</td><td>' + e(i.cat) + '</td><td class="r">' + rp(i.nw) + '</td><td>' + e(ROLES[r] + ' - ' + c.by + ' ' + fmtT(c.t)) + '</td></tr>'; }); h += '</table>'; }
  else h += '<p>Tidak ada.</p>';
  h += '<h2>Detail semua item</h2><table><tr><th>No</th><th>Item code</th><th>Deskripsi</th><th>Kategori</th><th>' + L_.lama + '</th><th>' + L_.baru + '</th><th>TL</th><th>Waktu foto</th><th>Lewat jam buka</th><th>MOD</th><th>SM</th><th>Catatan</th></tr>';
  all.forEach(function (i, k) { const t = C.TL[i.key]; const x = st(i, 'TL'); const v = x === 'todo' ? 'Belum' : (x === 'n' && !t ? 'Tidak ada stok' : hs(t)); h += '<tr><td>' + (k + 1) + '</td><td>' + e(i.code) + '</td><td>' + e(i.desc) + (pop ? '<br>' + e(i.uom) + (i.jenis === 'copot' ? ' <b>(COPOT POP)</b>' : '') : '') + '</td><td>' + e(i.cat) + '</td><td class="r">' + rp(i.old) + '</td><td class="r">' + rp(i.nw) + '</td><td' + (v === 'Tidak sesuai' ? ' class="bad"' : '') + '>' + v + '</td><td>' + (t && t.r !== 'N' ? e(fmtT(t.t)) : '') + '</td><td>' + (t && t.r !== 'N' ? (late(t) ? 'Ya' : 'Tidak') : '') + '</td><td>' + hs(C.MOD[i.key]) + '</td><td>' + hs(C.SM[i.key]) + '</td><td>' + e([t && t.n, C.MOD[i.key] && C.MOD[i.key].n, C.SM[i.key] && C.SM[i.key].n].filter(Boolean).join(' | ')) + '</td></tr>'; });
  h += '</table><table class="sig"><tr><td>Dibuat oleh (TL Commercial)<br><br><br>(.............................)</td><td>Diperiksa oleh (MOD)<br><br><br>(.............................)</td><td>Diketahui oleh (Store Manager)<br><br><br>(.............................)</td></tr></table></body></html>';

  const folder = dateFolder_(date);
  const pdfName = L_.pdf + date + '.pdf';
  const csvName = L_.csv + date + '.csv';
  [pdfName, csvName].forEach(function (n) { const it = folder.getFilesByName(n); while (it.hasNext()) it.next().setTrashed(true); });
  const pdf = folder.createFile(Utilities.newBlob(h, 'text/html', 'r.html').getAs('application/pdf').setName(pdfName));
  const L = [['Tanggal Tarikan', 'Item Code', 'Kategori', 'Deskripsi', pop ? 'Harga Promo' : 'Harga Baru', 'TL Hasil', pop ? 'TL Harga di POP' : 'TL Harga di Label', 'TL Waktu Foto', 'TL Lewat Jam Buka', 'MOD Hasil', 'SM Hasil', 'Catatan']];
  all.forEach(function (i) {
    const t = C.TL[i.key], m = C.MOD[i.key], sm2 = C.SM[i.key];
    const h2 = function (c) { return c ? (c.r === 'S' ? 'OK' : c.r === 'N' ? 'Tidak ada stok' : 'Tidak Sesuai') : ''; };
    L.push([fd(date), "'" + i.code, i.cat, i.desc, i.nw, t ? (t.r === 'N' ? 'Tidak Ada Display (tidak ada stok)' : 'Sudah dipasang - ' + h2(t)) : noStock(i) ? 'Tidak Ada Display (tidak ada stok)' : 'Belum difoto',
      t && t.p ? t.p.join(' / ') : '', t ? fmtT(t.t) : '', t && t.r !== 'N' ? (late(t) ? 'YA' : 'TIDAK') : '', h2(m), h2(sm2), [t && t.n, m && m.n, sm2 && sm2.n].filter(Boolean).join(' | ')]);
  });
  const csv = L.map(function (r) { return r.map(function (v) { v = String(v == null ? '' : v); return /[;"\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(';'); }).join('\r\n');
  folder.createFile(Utilities.newBlob('\uFEFF' + csv, 'text/csv', csvName));
  return { pdf: pdf, folder: folder };
}