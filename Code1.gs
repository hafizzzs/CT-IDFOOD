/**
 * ============================================================
 *  CONTROL TOWER — PT BGR Logistik Indonesia (BLI)
 *  Monitoring pekerjaan (Akan / Sedang / Selesai) + Tagihan per Kantor Wilayah
 * ------------------------------------------------------------
 *  Sumber "Akan & Sedang" : Spreadsheet monitoring (sheet MG-* dan GL-*)
 *  Sumber "Selesai"       : Upload Excel report selesai (disimpan di DB)
 *  Deploy                 : Deploy > New deployment > Web app
 * ============================================================
 */

const CT = {
  SOURCE_ID: '1fut9efiQH1eKr2CvtNOdx0Yh0NuE5Oax1ILE20BQwdI',   // 2026 - Monitoring Distribusi IDFood
  DB_ID: '160jnB_fgqHPcocmk7ubXid_0I3Hfk1azLhFzt6oX35Q',       // Control Tower BLI — Database
  SOURCE_SHEET_REGEX: /^\s*(MG|GL)\s*-/i,      // hanya sheet per pabrik (Big Data diabaikan agar tidak dobel)
  DB_NAME: 'Control Tower BLI — Database',
  SH_SELESAI: 'CT_Selesai',
  SH_LOG: 'CT_Upload_Log',
  SH_KANWIL: 'CT_Kanwil',
  CACHE_KEY: 'ct_v1',
  CACHE_TTL: 300,                               // detik
  TZ: 'Asia/Jakarta',
  UNMAPPED: 'Belum Dipetakan'
};

/* ---------- Definisi kolom (nama header + alias) ---------- */
const FIELDS = [
  { k: 'kanwil',      l: 'Kantor Wilayah',          a: ['KANWIL', 'KANTOR WILAYAH', 'WILAYAH', 'KANWIL BLI'] },
  { k: 'tglOrder',    l: 'Tanggal Order',           a: ['TANGGAL ORDER', 'TGL ORDER'], d: 1 },
  { k: 'komoditi',    l: 'Komoditi',                a: ['KOMODITI', 'KOMODITAS'] },
  { k: 'pabrik',      l: 'Asal Pabrik',             a: ['ASAL PABRIK', 'PABRIK', 'KODE PABRIK', 'ASAL'] },
  { k: 'penerima',    l: 'Penerima',                a: ['PENERIMA', 'CONSIGNEE'] },
  { k: 'kota',        l: 'Kota Tujuan',             a: ['KOTA TUJUAN', 'TUJUAN'] },
  { k: 'qty',         l: 'Qty',                     a: ['QTY', 'KUANTUM', 'JUMLAH', 'QUANTITY'], n: 1 },
  { k: 'uom',         l: 'UoM',                     a: ['UOM', 'SATUAN'] },
  { k: 'kemasan',     l: 'Kemasan',                 a: ['KEMASAN'] },
  { k: 'moda',        l: 'Moda',                    a: ['MODA', 'MODA ANGKUTAN', 'ARMADA'] },
  { k: 'tarif',       l: 'Tarif Jasa',              a: ['TARIF JASA (OTOMATIS)', 'TARIF JASA', 'TARIF'], n: 1 },
  { k: 'spb',         l: 'Nomor SPB',               a: ['NOMOR SPB', 'NO SPB', 'NO. SPB', 'SPB'] },
  { k: 'tglSpb',      l: 'Tanggal SPB',             a: ['TANGGAL SPB', 'TGL SPB'], d: 1 },
  { k: 'statusPra',   l: 'Status Armada Pra Muat',  a: ['STATUS ARMADA PRA MUAT'] },
  { k: 'tglMuat',     l: 'Tanggal Muat',            a: ['TANGGAL MUAT', 'TGL MUAT'], d: 1 },
  { k: 'vendor',      l: 'Milik/Vendor/Pelayaran',  a: ['NAMA MILIK/ VENDOR/ PELAYARAN', 'NAMA MILIK/VENDOR/PELAYARAN', 'VENDOR', 'PELAYARAN'] },
  { k: 'nopol',       l: 'No. Polisi / Container',  a: ['NOMOR POLISI/ CONTAINER', 'NOMOR POLISI', 'NOPOL', 'NO POLISI', 'NO CONTAINER'] },
  { k: 'sopir',       l: 'Nama Sopir',              a: ['NAMA SOPIR', 'SOPIR', 'DRIVER'] },
  { k: 'hp',          l: 'No. Handphone',           a: ['NOMOR HANDPHONE', 'NO HP'] },
  { k: 'atd',         l: 'ATD (Berangkat)',         a: ['ATD (TANGGAL BERANGKAT)', 'ATD', 'TANGGAL BERANGKAT'], d: 1 },
  { k: 'bl',          l: 'Nomor BL',                a: ['NOMOR BL (LAUT)', 'NOMOR BL', 'NO BL'] },
  { k: 'statusPasca', l: 'Status Armada Pasca Muat',a: ['STATUS ARMADA PASCA MUAT'] },
  { k: 'ata',         l: 'ATA (Tiba)',              a: ['ATA (TANGGAL TIBA)', 'ATA', 'TANGGAL TIBA'], d: 1 },
  { k: 'bongkar',     l: 'Tanggal Bongkar',         a: ['TANGGAL BONGKAR', 'TGL BONGKAR'], d: 1 },
  { k: 'vendorDoor',  l: 'Vendor Dooring',          a: ['NAMA VENDOR DOORING (LAUT)'] },
  { k: 'statusDok',   l: 'Status SPB & SJ',         a: ['STATUS SPB & SJ', 'STATUS SPB SJ', 'STATUS DOKUMEN'] },
  { k: 'noInv',       l: 'Nomor Invoice',           a: ['NOMOR INVOICE', 'NO INVOICE'] },
  { k: 'nilaiInv',    l: 'Nilai Invoice',           a: ['NILAI INVOICE', 'NILAI TAGIHAN'], n: 1 },
  { k: 'statusInv',   l: 'Status Invoice',          a: ['STATUS INVOICE', 'STATUS TAGIHAN'] },
  { k: 'tglTerimaInv',l: 'Tgl Terima Invoice IDFOOD', a: ['TANGGAL TERIMA INVOICE ID FOOD', 'TANGGAL TERIMA INVOICE IDFOOD', 'TANGGAL TERIMA INVOICE'], d: 1 },
  { k: 'tglBayar',    l: 'Tanggal Bayar Invoice',   a: ['TANGGAL BAYAR INVOICE', 'TANGGAL BAYAR', 'TGL BAYAR'], d: 1 },
  { k: 'tglInvVendor',l: 'Tgl Terima Invoice Vendor', a: ['TANGGAL TERIMA INVOICE VENDOR'], d: 1 },
  { k: 'statusInvVendor', l: 'Status Invoice Vendor', a: ['STATUS INVOICE VENDOR'] }
];
const FIELD_KEYS = FIELDS.map(f => f.k);

/* Kolom yang dikirim ke browser (ringkas → payload kecil) */
const OUT = ['kanwil', 'sheet', 'ph', 'rep', 'stage', 'val', 'tglOrder', 'komoditi', 'pabrik', 'penerima', 'kota',
  'qty', 'uom', 'kemasan', 'moda', 'tarif', 'spb', 'tglSpb', 'statusPra', 'tglMuat', 'vendor', 'nopol', 'sopir',
  'atd', 'bl', 'statusPasca', 'ata', 'bongkar', 'statusDok', 'noInv', 'nilaiInv', 'statusInv', 'tglTerimaInv',
  'tglBayar', 'statusInvVendor'];

/* ============================ WEB APP ============================ */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Control Tower · BGR Logistik Indonesia')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/** Jalankan SEKALI dari editor untuk memberi izin akses & mengecek koneksi ke database */
function setup() {
  const db = getDb_();
  seedKanwil_(db);
  Logger.log('DB siap: ' + db.getUrl());
  return db.getUrl();
}

/* ============================ API ============================ */
function getDashboardData(force) {
  if (!force) {
    const hit = cacheGet_(CT.CACHE_KEY);
    if (hit) return hit;
  }
  const payload = JSON.stringify(buildData_());
  cachePut_(CT.CACHE_KEY, payload);
  return payload;
}

function previewUpload(header) {
  const map = mapHeader_(header);
  const mapped = FIELDS.filter(f => map[f.k] != null).map(f => ({ k: f.k, l: f.l, h: String(header[map[f.k]]) }));
  const warn = [];
  if (map.spb == null && map.nopol == null) warn.push('Kolom NOMOR SPB / NOMOR POLISI tidak ditemukan — data tidak bisa dicocokkan.');
  if (map.nilaiInv == null && map.tarif == null) warn.push('Kolom NILAI INVOICE / TARIF tidak ditemukan — nilai tagihan akan 0.');
  if (map.kanwil == null && map.pabrik == null) warn.push('Kolom KANWIL / ASAL PABRIK tidak ada — Kanwil akan "Belum Dipetakan".');
  return { mapped: mapped, warn: warn, total: header.length };
}

/**
 * Menyimpan baris report selesai. Dipanggil per chunk dari browser.
 * meta = { batchId, fileName, sheetName, chunk, totalChunks }
 */
function ingestUpload(meta, header, rows) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const map = mapHeader_(header);
    if (map.spb == null && map.nopol == null && map.tglOrder == null) {
      throw new Error('Header tidak dikenali. Pastikan file memakai header seperti NOMOR SPB, NOMOR POLISI, TANGGAL ORDER.');
    }
    const stamp = Utilities.formatDate(new Date(), CT.TZ, 'yyyy-MM-dd HH:mm');
    const recs = [];
    rows.forEach(r => {
      const rec = rowToRec_(r, map);
      if (!rec) return;
      recs.push([keyOf_(rec), meta.batchId, meta.fileName, stamp].concat(FIELD_KEYS.map(k => rec[k] === undefined ? '' : rec[k])));
    });

    const db = getDb_();
    const sh = db.getSheetByName(CT.SH_SELESAI);
    const width = 4 + FIELD_KEYS.length;
    const last = sh.getLastRow();
    const old = last > 1 ? sh.getRange(2, 1, last - 1, width).getValues() : [];
    const newKeys = new Set(recs.map(r => r[0]));
    const kept = old.filter(r => !newKeys.has(r[0]));
    const out = kept.concat(recs);
    if (last > 1) sh.getRange(2, 1, last - 1, width).clearContent();
    if (out.length + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), out.length + 1 - sh.getMaxRows() + 500);
    if (out.length) {
      sh.getRange(2, 1, out.length, width).setNumberFormat('@').setValues(out);   // simpan sebagai teks → aman & cepat
    }
    upsertLog_(db, meta, recs.length, old.length - kept.length, stamp);
    cacheClear_(CT.CACHE_KEY);
    return { inserted: recs.length, replaced: old.length - kept.length };
  } finally {
    lock.releaseLock();
  }
}

function listUploads() {
  const sh = getDb_().getSheetByName(CT.SH_LOG);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 7).getDisplayValues()
    .map(r => ({ batchId: r[0], file: r[1], sheet: r[2], rows: +r[3] || 0, replaced: +r[4] || 0, user: r[5], at: r[6] }))
    .reverse();
}

function deleteUpload(batchId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const db = getDb_();
    const sh = db.getSheetByName(CT.SH_SELESAI);
    const width = 4 + FIELD_KEYS.length;
    const last = sh.getLastRow();
    if (last > 1) {
      const all = sh.getRange(2, 1, last - 1, width).getValues();
      const kept = all.filter(r => String(r[1]) !== String(batchId));
      sh.getRange(2, 1, last - 1, width).clearContent();
      if (kept.length) sh.getRange(2, 1, kept.length, width).setValues(kept);
    }
    const lg = db.getSheetByName(CT.SH_LOG);
    const ids = lg.getRange(1, 1, lg.getLastRow(), 1).getValues();
    for (let i = ids.length - 1; i >= 1; i--) if (String(ids[i][0]) === String(batchId)) lg.deleteRow(i + 1);
    cacheClear_(CT.CACHE_KEY);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/* ============================ CORE ============================ */
function buildData_() {
  const db = getDb_();
  const kmap = loadKanwil_(db);
  const src = SpreadsheetApp.openById(CT.SOURCE_ID);
  const warnings = [];
  const codeKw = {};          // kode pabrik → kanwil (dipelajari dari sheet monitoring)
  const sheetRows = [];
  const today = Utilities.formatDate(new Date(), CT.TZ, 'yyyy-MM-dd');

  src.getSheets().forEach(sh => {
    const name = sh.getName();
    if (!CT.SOURCE_SHEET_REGEX.test(name)) return;
    const values = sh.getDataRange().getValues();
    const h = findHeader_(values);
    if (h.row < 0) { warnings.push('Header tidak ditemukan di sheet "' + name + '"'); return; }
    const kwSheet = kmap.bySheet[name] || guessKanwil_(name) || CT.UNMAPPED;
    for (let i = h.row + 1; i < values.length; i++) {
      const rec = rowToRec_(values[i], h.map);
      if (!rec) continue;
      rec.sheet = name;
      rec.kanwil = normKanwil_(rec.kanwil) || kmap.byCode[norm_(rec.pabrik)] || kwSheet;
      if (rec.pabrik && !codeKw[norm_(rec.pabrik)]) codeKw[norm_(rec.pabrik)] = rec.kanwil;
      rec.ph = phaseOf_(rec);
      rec.rep = false;
      sheetRows.push(rec);
    }
  });

  // Report selesai (upload)
  const up = db.getSheetByName(CT.SH_SELESAI);
  const upRows = [];
  const lastUp = up.getLastRow();
  if (lastUp > 1) {
    const vals = up.getRange(2, 1, lastUp - 1, 4 + FIELD_KEYS.length).getValues();
    vals.forEach(v => {
      const rec = { _key: String(v[0]), sheet: 'Upload · ' + v[2] };
      FIELDS.forEach((f, j) => {
        const raw = v[4 + j];
        rec[f.k] = f.d ? toISO_(raw) : f.n ? toNum_(raw) : clean_(raw);
      });
      rec.kanwil = normKanwil_(rec.kanwil) || kmap.byCode[norm_(rec.pabrik)] || codeKw[norm_(rec.pabrik)] || CT.UNMAPPED;
      rec.ph = 'selesai';
      rec.rep = true;
      upRows.push(rec);
    });
  }

  // Gabung: report upload menjadi acuan utama untuk baris yang sama (SPB + Nopol)
  const upKeys = new Set(upRows.map(r => r._key));
  const merged = sheetRows.filter(r => !upKeys.has(keyOf_(r))).concat(upRows);
  merged.forEach(r => {
    r.stage = stageOf_(r);
    r.val = r.nilaiInv || r.tarif || 0;
  });

  return {
    generatedAt: Utilities.formatDate(new Date(), CT.TZ, "d MMM yyyy, HH:mm"),
    today: today,
    source: src.getName(),
    sourceUrl: src.getUrl(),
    dbUrl: db.getUrl(),
    cols: OUT,
    rows: merged.map(r => OUT.map(k => r[k] === undefined ? '' : r[k])),
    uploads: listUploads(),
    warnings: warnings
  };
}

/* Klasifikasi fase pekerjaan */
function phaseOf_(r) {
  const pasca = String(r.statusPasca || '').toUpperCase();
  if (r.bongkar || r.ata || /TIBA DI TUJUAN|SELESAI|BONGKAR/.test(pasca)) return 'selesai';
  if (r.tglMuat || r.atd || pasca) return 'sedang';
  return 'akan';
}

/* Tahap tagihan ke IDFOOD */
function stageOf_(r) {
  const s = String(r.statusInv || '').toUpperCase();
  if (r.tglBayar) return 'dibayar';
  if (/BELUM/.test(s)) return 'belum';
  if (/DIBAYAR|LUNAS|PAID|CAIR/.test(s)) return 'dibayar';
  if (/DITERIMA|ID ?FOOD|RNI/.test(s) || r.tglTerimaInv) return 'diterima';
  if (/KEU|PROSES|DIBUAT|TERBIT/.test(s) || r.noInv) return 'keu';
  return 'belum';
}

/* ============================ PARSER ============================ */
function norm_(s) { return String(s == null ? '' : s).toUpperCase().replace(/[^A-Z0-9]/g, ''); }
function clean_(v) {
  if (v == null) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') return toISO_(v);
  return String(v).replace(/\s+/g, ' ').trim();
}

function mapHeader_(header) {
  const map = {};
  const used = {};
  const H = header.map(norm_);
  // 1) exact match
  FIELDS.forEach(f => {
    const al = f.a.map(norm_);
    for (let c = 0; c < H.length; c++) {
      if (!used[c] && H[c] && al.indexOf(H[c]) >= 0) { map[f.k] = c; used[c] = 1; break; }
    }
  });
  // 2) prefix match untuk yang belum ketemu
  FIELDS.forEach(f => {
    if (map[f.k] != null) return;
    const al = f.a.map(norm_).filter(a => a.length >= 5);
    for (let c = 0; c < H.length; c++) {
      if (!used[c] && H[c] && al.some(a => H[c].indexOf(a) === 0)) { map[f.k] = c; used[c] = 1; break; }
    }
  });
  return map;
}

function findHeader_(values) {
  let best = { row: -1, map: {}, n: 0 };
  for (let i = 0; i < Math.min(15, values.length); i++) {
    const m = mapHeader_(values[i]);
    const n = Object.keys(m).length;
    if (n >= 4 && n > best.n) best = { row: i, map: m, n: n };
  }
  return best;
}

function rowToRec_(row, map) {
  const rec = {};
  FIELDS.forEach(f => {
    const c = map[f.k];
    if (c == null) return;
    const raw = row[c];
    rec[f.k] = f.d ? toISO_(raw) : f.n ? toNum_(raw) : clean_(raw);
  });
  if (!rec.tglOrder && !rec.spb && !rec.nopol) return null;
  return rec;
}

function keyOf_(r) {
  const base = norm_(r.spb) || ('T' + (r.tglOrder || '') + norm_(r.kota));
  return base + '|' + norm_(r.nopol);
}

const MONTHS_ = { JAN: 1, FEB: 2, MAR: 3, APR: 4, MEI: 5, MAY: 5, JUN: 6, JUL: 7, AGU: 8, AGT: 8, AUG: 8, SEP: 9, OKT: 10, OCT: 10, NOV: 11, DES: 12, DEC: 12 };
function pad_(n) { return (n < 10 ? '0' : '') + n; }
function ymd_(y, m, d) {
  if (y < 100) y += 2000;
  if (!(m >= 1 && m <= 12 && d >= 1 && d <= 31)) return '';
  return y + '-' + pad_(m) + '-' + pad_(d);
}
function toISO_(v) {
  if (v === '' || v == null) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return '';
    return typeof Utilities !== 'undefined' ? Utilities.formatDate(v, CT.TZ, 'yyyy-MM-dd') : v.toISOString().slice(0, 10);
  }
  if (typeof v === 'number') {                       // serial Excel
    if (v > 20000 && v < 80000) return new Date(Math.round((v - 25569) * 864e5)).toISOString().slice(0, 10);
    return '';
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return ymd_(+m[1], +m[2], +m[3]);
  m = s.match(/(\d{1,2})[\s\-\/\.]+([A-Za-z]{3,})[a-z]*[\s\-\/\.,]+(\d{2,4})/);
  if (m) { const mo = MONTHS_[m[2].slice(0, 3).toUpperCase()]; if (mo) return ymd_(+m[3], mo, +m[1]); }
  m = s.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})$/);   // dd/mm/yyyy (format Indonesia)
  if (m) return ymd_(+m[3], +m[2], +m[1]);
  return '';
}
function toNum_(v) {
  if (typeof v === 'number') return v;
  if (v == null) return 0;
  let s = String(v).replace(/rp|idr|\s/gi, '');
  if (!s || s === '-' || s === '–') return 0;
  if (/,/.test(s) && /\./.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  else if (/^-?\d{1,3}(\.\d{3})+$/.test(s)) s = s.replace(/\./g, '');
  else if (/^-?\d{1,3}(,\d{3})+$/.test(s)) s = s.replace(/,/g, '');
  else s = s.replace(',', '.');
  const n = parseFloat(s.replace(/[^0-9.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

/* ============================ KANWIL ============================ */
const KANWIL_LIST = ['Kanwil Medan', 'Kanwil Palembang', 'Kanwil Jakarta', 'Kanwil Surabaya', 'Kanwil Mataram', 'Kanwil Makassar'];

/** Samakan penulisan: "Jakarta", "KANWIL JAKARTA", "Kanwil DKI Jakarta" → "Kanwil Jakarta" */
function normKanwil_(v) {
  const s = String(v || '').toUpperCase();
  if (!s.trim()) return '';
  for (let i = 0; i < KANWIL_LIST.length; i++) {
    if (s.indexOf(KANWIL_LIST[i].slice(7).toUpperCase()) >= 0) return KANWIL_LIST[i];
  }
  return String(v).trim();
}

/** Tebakan awal Kanwil dari nama kota di nama sheet (bisa dikoreksi di tab CT_Kanwil) */
function guessKanwil_(sheetName) {
  const s = String(sheetName).toUpperCase();
  const rules = [
    [/JAKARTA|MARUNDA|PRIOK|BGRLI|ILUVA|TANGERANG|SERANG|CILEGON|BEKASI|BOGOR|DEPOK|KARAWANG|CIKARANG|BANDUNG|CIREBON|MAJALENGKA|SUBANG|PURWAKARTA/, 'Kanwil Jakarta'],
    [/MEDAN|BELAWAN|ACEH|PEKANBARU|DUMAI|PADANG|BATAM/, 'Kanwil Medan'],
    [/PALEMBANG|LAMPUNG|JAMBI|BENGKULU|BANGKA|PANJANG/, 'Kanwil Palembang'],
    [/SURABAYA|GRESIK|SIDOARJO|MALANG|KEDIRI|SEMARANG|SOLO|JEMBER|BANYUWANGI|TUBAN|YOGYA/, 'Kanwil Surabaya'],
    [/MATARAM|LOMBOK|BIMA|SUMBAWA|BALI|DENPASAR|KUPANG/, 'Kanwil Mataram'],
    [/MAKASSAR|KENDARI|MANADO|BITUNG|PALU|GORONTALO|AMBON|TERNATE|SORONG|JAYAPURA|BAUBAU/, 'Kanwil Makassar']
  ];
  for (let i = 0; i < rules.length; i++) if (rules[i][0].test(s)) return rules[i][1];
  return '';
}

function loadKanwil_(db) {
  const sh = db.getSheetByName(CT.SH_KANWIL);
  const out = { bySheet: {}, byCode: {} };
  const last = sh.getLastRow();
  if (last < 2) return out;
  sh.getRange(2, 1, last - 1, 3).getDisplayValues().forEach(r => {
    const kw = normKanwil_(r[2]);
    if (!kw) return;
    if (r[0]) out.bySheet[String(r[0]).trim()] = kw;
    if (r[1]) out.byCode[norm_(r[1])] = kw;
  });
  return out;
}

function seedKanwil_(db) {
  const sh = db.getSheetByName(CT.SH_KANWIL);
  const existing = new Set(sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : []);
  const add = SpreadsheetApp.openById(CT.SOURCE_ID).getSheets().map(s => s.getName())
    .filter(n => CT.SOURCE_SHEET_REGEX.test(n) && !existing.has(n))
    .map(n => [n, '', guessKanwil_(n) || CT.UNMAPPED]);
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 3).setValues(add);
}

/* ============================ DB ============================ */
function getDb_() {
  const props = PropertiesService.getScriptProperties();
  let id = CT.DB_ID || props.getProperty('DB_ID');
  let db = null;
  if (id) { try { db = SpreadsheetApp.openById(id); } catch (e) { db = null; } }
  if (!db) {
    db = SpreadsheetApp.create(CT.DB_NAME);
    props.setProperty('DB_ID', db.getId());
  }
  ensureSheet_(db, CT.SH_SELESAI, ['KEY', 'BATCH_ID', 'FILE', 'UPLOADED_AT'].concat(FIELD_KEYS));
  ensureSheet_(db, CT.SH_LOG, ['BATCH_ID', 'FILE', 'SHEET', 'ROWS', 'REPLACED', 'USER', 'UPLOADED_AT']);
  const kw = ensureSheet_(db, CT.SH_KANWIL, ['SHEET SUMBER', 'KODE PABRIK (opsional)', 'KANTOR WILAYAH']);
  if (kw.getLastRow() < 2) seedKanwil_(db);
  const def = db.getSheetByName('Sheet1');
  if (def && db.getSheets().length > 1) db.deleteSheet(def);
  return db;
}

function ensureSheet_(db, name, header) {
  let sh = db.getSheetByName(name);
  if (!sh) {
    sh = db.insertSheet(name);
    sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function upsertLog_(db, meta, inserted, replaced, stamp) {
  const sh = db.getSheetByName(CT.SH_LOG);
  const last = sh.getLastRow();
  if (last > 1) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(meta.batchId)) {
        const r = sh.getRange(i + 2, 4, 1, 2);
        const cur = r.getValues()[0];
        r.setValues([[(+cur[0] || 0) + inserted, (+cur[1] || 0) + replaced]]);
        return;
      }
    }
  }
  let user = '';
  try { user = Session.getActiveUser().getEmail(); } catch (e) { }
  sh.appendRow([meta.batchId, meta.fileName, meta.sheetName || '', inserted, replaced, user, stamp]);
}

/* ============================ CACHE (chunked) ============================ */
function cachePut_(key, str) {
  try {
    const c = CacheService.getScriptCache();
    const size = 90000, parts = {};
    const n = Math.ceil(str.length / size);
    if (n > 200) return;
    for (let i = 0; i < n; i++) parts[key + '_' + i] = str.substr(i * size, size);
    parts[key + '_n'] = String(n);
    c.putAll(parts, CT.CACHE_TTL);
  } catch (e) { }
}
function cacheGet_(key) {
  try {
    const c = CacheService.getScriptCache();
    const n = +c.get(key + '_n');
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + '_' + i);
    const got = c.getAll(keys);
    let s = '';
    for (let i = 0; i < n; i++) { if (got[keys[i]] == null) return null; s += got[keys[i]]; }
    return s;
  } catch (e) { return null; }
}
function cacheClear_(key) {
  try { CacheService.getScriptCache().remove(key + '_n'); } catch (e) { }
}
