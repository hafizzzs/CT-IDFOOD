/**
 * ============================================================
 *  CONTROL TOWER — PT BGR Logistik Indonesia (BLI)
 *  Monitoring pekerjaan (Akan / Sedang / Selesai) + Tagihan per Kantor Wilayah
 * ------------------------------------------------------------
 *  Sumber "Akan & Sedang" : Spreadsheet monitoring (sheet MG-*, GL-*, dan BULK- / INL-)
 *  Jenis pekerjaan        : Bulk (supplier INL → repacker) dan Distribusi (repacker → cabang)
 *  Sumber "Selesai"       : Upload Excel report selesai (disimpan di DB)
 *  Deploy                 : Deploy > New deployment > Web app
 * ============================================================
 */

const CT = {
  SOURCE_ID: '1fut9efiQH1eKr2CvtNOdx0Yh0NuE5Oax1ILE20BQwdI',   // 2026 - Monitoring Distribusi IDFood
  DB_ID: '160jnB_fgqHPcocmk7ubXid_0I3Hfk1azLhFzt6oX35Q',       // Control Tower BLI — Database
  SOURCE_SHEET_REGEX: /^\s*(MG|GL|BULK|INL)\s*-/i, // sheet per pabrik + sheet bulk (Big Data diabaikan agar tidak dobel)
  BULK_SHEET_REGEX: /^\s*(BULK|INL)\s*-/i,           // sheet khusus pekerjaan bulk INL → repacker
  REPACKER_SHEET_REGEX: /^\s*(MG|GL)\s*-/i,         // kode ASAL PABRIK di sheet ini = repacker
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
  { k: 'statusInvVendor', l: 'Status Invoice Vendor', a: ['STATUS INVOICE VENDOR'] },
  { k: 'jenis',       l: 'Jenis Pekerjaan',         a: ['JENIS PEKERJAAN', 'JENIS', 'TIPE PEKERJAAN', 'JENIS ANGKUTAN', 'KATEGORI'] }   // selalu kolom terakhir di CT_Selesai
];

/* Dua jenis pekerjaan */
const JENIS = { bulk: 'Bulk INL → Repacker', distribusi: 'Repacker → Cabang' };
/* Nama repacker yang dikenal (selain kode pabrik di sheet MG-/GL-) */
const REPACKER_HINTS = /REPACK|MULTIMAS|LESTARI JAYA|PESONA|APICAL|ASIANAGRO|SINARMAS|PRISCOLIN|PRIMUS|MIKIE|HEFICO|INDO SULTAN|ILUVA/;
const FIELD_KEYS = FIELDS.map(f => f.k);

/* Kolom yang dikirim ke browser (ringkas → payload kecil) */
const OUT = ['kanwil', 'sheet', 'ph', 'rep', 'stage', 'val', 'tglOrder', 'komoditi', 'pabrik', 'penerima', 'kota',
  'qty', 'uom', 'kemasan', 'moda', 'tarif', 'spb', 'tglSpb', 'statusPra', 'tglMuat', 'vendor', 'nopol', 'sopir',
  'atd', 'bl', 'statusPasca', 'ata', 'bongkar', 'statusDok', 'noInv', 'nilaiInv', 'statusInv', 'tglTerimaInv',
  'tglBayar', 'statusInvVendor', 'jenis', 'key'];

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

/**
 * Menyimpan baris report selesai (UPSERT). Dipanggil per chunk dari browser.
 *  - Baris dengan kunci baru            → DITAMBAHKAN sebagai report baru
 *  - Baris dengan kunci yang sudah ada → DIKOREKSI (sel kosong di file tidak menghapus isi lama)
 * Kunci = NOMOR SPB + NOMOR POLISI (lihat keyOf_).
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
    const built = buildRecs_(rows, map);
    const stamp = Utilities.formatDate(new Date(), CT.TZ, 'yyyy-MM-dd HH:mm');
    const db = getDb_();
    const sh = db.getSheetByName(CT.SH_SELESAI);
    const width = 4 + FIELD_KEYS.length;
    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, width).getValues() : [];
    const idx = {};
    data.forEach((r, i) => { idx[String(r[0])] = i; });

    let added = 0, updated = 0;
    built.recs.forEach(rec => {
      if (rec.jenis) rec.jenis = JENIS[normJenis_(rec.jenis)] || rec.jenis;
      // baris kembar di file yang sama tapi terpecah di chunk berbeda → jangan saling timpa
      let key = rec._key, n = rec._occ;
      while (idx[key] != null && String(data[idx[key]][1]) === String(meta.batchId)) key = rec._base + '#' + (++n);
      const vals = FIELD_KEYS.map(k => rec[k] === undefined || rec[k] === null ? '' : rec[k]);
      if (idx[key] != null) {                                   // KOREKSI
        const row = data[idx[key]];
        vals.forEach((v, j) => { if (v !== '' && v !== 0) row[4 + j] = v; });
        row[2] = meta.fileName; row[3] = stamp;                 // BATCH_ID tetap milik upload yang pertama menambah baris
        updated++;
      } else {                                                  // REPORT BARU
        idx[key] = data.length;
        data.push([key, meta.batchId, meta.fileName, stamp].concat(vals));
        added++;
      }
    });

    if (data.length + 1 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), data.length + 1 - sh.getMaxRows() + 500);
    if (data.length) sh.getRange(2, 1, data.length, width).setNumberFormat('@').setValues(data.map(r => r.map(v => v instanceof Date ? toISO_(v) : String(v))));
    upsertLog_(db, meta, added, updated, stamp);
    cacheClear_(CT.CACHE_KEY);
    return { added: added, updated: updated, skipped: built.skipped, dupInFile: built.dup };
  } finally {
    lock.releaseLock();
  }
}

/** Simulasi upload tanpa menyimpan: berapa baris baru, berapa koreksi */
function previewUpload(header, rows) {
  const map = mapHeader_(header);
  const mapped = FIELDS.filter(f => map[f.k] != null).map(f => ({ k: f.k, l: f.l, h: String(header[map[f.k]]) }));
  const warn = [];
  if (map.spb == null && map.nopol == null) warn.push('Kolom NOMOR SPB / NOMOR POLISI tidak ditemukan. Baris dicocokkan dari tanggal, rute dan invoice, sehingga koreksi bisa tidak tepat.');
  if (map.nilaiInv == null && map.tarif == null) warn.push('Kolom NILAI INVOICE / TARIF tidak ditemukan. Nilai tagihan akan 0.');
  if (map.kanwil == null && map.pabrik == null) warn.push('Kolom KANWIL / ASAL PABRIK tidak ada. Kanwil akan "Belum Dipetakan".');
  if (map.jenis == null) warn.push('Kolom JENIS PEKERJAAN tidak ada. Jenis ditentukan otomatis dari asal, penerima, kemasan dan moda.');
  const out = { mapped: mapped, warn: warn, total: header.length, added: 0, updated: 0, skipped: 0, dup: 0, monitoring: 0, bulk: 0, distribusi: 0 };
  if (!rows) return out;
  const built = buildRecs_(rows, map);
  const sh = getDb_().getSheetByName(CT.SH_SELESAI);
  const last = sh.getLastRow();
  const keys = new Set(last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : []);
  // kunci pekerjaan yang masih tercatat di monitoring (akan / sedang / selesai belum di-report)
  let monKeys = new Set();
  try {
    const d = JSON.parse(getDashboardData(false));
    const ki = d.cols.indexOf('key'), ri = d.cols.indexOf('rep');
    monKeys = new Set(d.rows.filter(r => !r[ri]).map(r => r[ki]));
  } catch (e) { }
  const repSet = repackerSet_();
  built.recs.forEach(r => {
    if (keys.has(r._key)) out.updated++; else out.added++;
    if (monKeys.has(r._base)) out.monitoring++;
    out[jenisOf_(r, '', repSet)]++;
  });
  out.skipped = built.skipped; out.dup = built.dup;
  return out;
}

/** Baris → record + kunci unik. Baris kembar di satu file diberi akhiran #2, #3 agar tetap tersimpan. */
function buildRecs_(rows, map) {
  const recs = [], seen = {};
  let skipped = 0, dup = 0;
  rows.forEach(r => {
    const rec = rowToRec_(r, map);
    if (!rec) { if (r.some(c => c !== '' && c != null)) skipped++; return; }
    const base = keyOf_(rec);
    seen[base] = (seen[base] || 0) + 1;
    if (seen[base] > 1) dup++;
    rec._base = base;
    rec._occ = seen[base];
    rec._key = seen[base] > 1 ? base + '#' + seen[base] : base;
    recs.push(rec);
  });
  return { recs: recs, skipped: skipped, dup: dup };
}

function listUploads() {
  const sh = getDb_().getSheetByName(CT.SH_LOG);
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 7).getDisplayValues()
    .map(r => ({ batchId: r[0], file: r[1], sheet: r[2], added: +r[3] || 0, updated: +r[4] || 0, user: r[5], at: r[6] }))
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
      rec._kwEx = !!normKanwil_(rec.kanwil);              // Kanwil diisi eksplisit di data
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
      rec._kwEx = !!normKanwil_(rec.kanwil);
      rec.kanwil = normKanwil_(rec.kanwil) || kmap.byCode[norm_(rec.pabrik)] || codeKw[norm_(rec.pabrik)] || CT.UNMAPPED;
      rec.ph = 'selesai';
      rec.rep = true;
      upRows.push(rec);
    });
  }

  // Gabung: report upload menjadi acuan utama untuk baris yang sama (SPB + Nopol)
  // Report upload = acuan utama. Sel kosong di report dilengkapi dari data monitoring.
  const monByKey = {};
  sheetRows.forEach(r => { const k = keyOf_(r); if (!monByKey[k]) monByKey[k] = r; });
  const upKeys = new Set();
  upRows.forEach(u => {
    const base = u._key.split('#')[0];
    upKeys.add(base);
    const m = monByKey[base];
    if (!m || u._key !== base) return;
    FIELD_KEYS.forEach(k => { if ((u[k] === '' || u[k] === 0 || u[k] == null) && m[k]) u[k] = m[k]; });
    if (u.kanwil === CT.UNMAPPED && m.kanwil) u.kanwil = m.kanwil;
  });
  const merged = sheetRows.filter(r => !upKeys.has(keyOf_(r))).concat(upRows);
  const repSet = repackerSet_(sheetRows);
  merged.forEach(r => {
    r.stage = stageOf_(r);
    r.val = r.nilaiInv || r.tarif || 0;
    r.key = r._key ? r._key.split('#')[0] : keyOf_(r);
    const jn = jenisOf_(r, r.rep ? '' : r.sheet, repSet);
    r.jenis = JENIS[jn];
    // Bulk INL → Repacker dicatat di Kanwil ASAL (lokasi muat supplier), kecuali kolom KANWIL diisi
    if (jn === 'bulk' && !r._kwEx) { const o = originKanwil_(r.pabrik, kmap); if (o) r.kanwil = o; }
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

/* Jenis pekerjaan: 'bulk' (supplier INL → repacker) atau 'distribusi' (repacker → cabang) */
function normJenis_(v) {
  const s = String(v || '').toUpperCase();
  if (!s.trim()) return '';
  if (/BULK|CURAH|INL|SUPPLIER/.test(s) && !/CABANG/.test(s.split(/→|->|KE /).pop())) return 'bulk';
  if (/CABANG|DISTRIBUSI|REPACKER\s*(→|->|KE)/.test(s)) return 'distribusi';
  return '';
}
function jenisOf_(r, sheetName, repSet) {
  const ex = normJenis_(r.jenis);
  if (ex) return ex;
  if (sheetName && CT.BULK_SHEET_REGEX.test(sheetName)) return 'bulk';
  if (sheetName && CT.REPACKER_SHEET_REGEX.test(sheetName)) return 'distribusi';
  const asal = String(r.pabrik || '').toUpperCase();
  if (/(^|[^A-Z])INL([^A-Z]|$)|NABATI LESTARI/.test(asal)) return 'bulk';
  const pen = String(r.penerima || '').toUpperCase();
  if ((repSet && repSet.has(norm_(r.penerima))) || REPACKER_HINTS.test(pen)) return 'bulk';
  if (/CURAH|BULK|TANK|ISO|FLEXI/.test(String(r.kemasan || '') + ' ' + String(r.moda || '').toUpperCase())) return 'bulk';
  return 'distribusi';
}
/* Kode repacker = kode ASAL PABRIK di sheet MG-/GL- (dipakai untuk mengenali penerima bulk) */
function repackerSet_(sheetRows) {
  const set = new Set();
  if (sheetRows) {
    sheetRows.forEach(r => { if (CT.REPACKER_SHEET_REGEX.test(r.sheet || '') && r.pabrik) set.add(norm_(r.pabrik)); });
  } else {
    try { const d = JSON.parse(getDashboardData(false)); const pi = d.cols.indexOf('pabrik'), si = d.cols.indexOf('sheet');
      d.rows.forEach(r => { if (CT.REPACKER_SHEET_REGEX.test(r[si] || '') && r[pi]) set.add(norm_(r[pi])); }); } catch (e) { }
  }
  return set;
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
  const spb = norm_(r.spb), np = norm_(r.nopol);
  if (spb) return spb + '|' + np;                                        // kunci utama: SPB + nopol
  if (np) return 'N|' + np + '|' + (r.tglOrder || '') + '|' + (r.tglMuat || r.atd || r.bongkar || '') + '|' + norm_(r.kota);
  return 'X|' + [r.tglOrder, r.tglMuat || r.atd, r.bongkar, norm_(r.pabrik), norm_(r.kota), norm_(r.penerima),
    norm_(r.noInv), r.qty || '', r.nilaiInv || r.tarif || ''].join('|');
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
    [/MEDAN|BELAWAN|SEI MANGKEI|SIMALUNGUN|KUALA TANJUNG|ACEH|PEKANBARU|DUMAI|PADANG|BATAM/, 'Kanwil Medan'],
    [/PALEMBANG|LAMPUNG|JAMBI|BENGKULU|BANGKA|PANJANG/, 'Kanwil Palembang'],
    [/SURABAYA|GRESIK|SIDOARJO|MALANG|KEDIRI|SEMARANG|SOLO|JEMBER|BANYUWANGI|TUBAN|YOGYA/, 'Kanwil Surabaya'],
    [/MATARAM|LOMBOK|BIMA|SUMBAWA|BALI|DENPASAR|KUPANG/, 'Kanwil Mataram'],
    [/MAKASSAR|KENDARI|MANADO|BITUNG|PALU|GORONTALO|AMBON|TERNATE|SORONG|JAYAPURA|BAUBAU/, 'Kanwil Makassar']
  ];
  for (let i = 0; i < rules.length; i++) if (rules[i][0].test(s)) return rules[i][1];
  return '';
}

/** Kanwil asal dari kode/nama ASAL PABRIK: CT_Kanwil (kode penuh atau awalan sebelum "-"), lalu nama kota */
function originKanwil_(pabrik, kmap) {
  const p = String(pabrik || '');
  if (!p) return '';
  const full = norm_(p), prefix = norm_(p.split(/[-\s\/]/)[0]);
  return kmap.byCode[full] || kmap.byCode[prefix] || guessKanwil_(p) ||
    (/(^|[^A-Z])INL([^A-Z]|$)|NABATI LESTARI/i.test(p) ? 'Kanwil Medan' : '');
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
  const sel = ensureSheet_(db, CT.SH_SELESAI, ['KEY', 'BATCH_ID', 'FILE', 'UPLOADED_AT'].concat(FIELD_KEYS));
  const needCols = 4 + FIELD_KEYS.length;
  if (sel.getMaxColumns() < needCols) {
    sel.insertColumnsAfter(sel.getMaxColumns(), needCols - sel.getMaxColumns());
    sel.getRange(1, needCols).setValue('JENIS PEKERJAAN').setFontWeight('bold');
  }
  ensureSheet_(db, CT.SH_LOG, ['BATCH_ID', 'FILE', 'SHEET', 'BARIS BARU', 'BARIS DIKOREKSI', 'USER', 'UPLOADED_AT']);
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
