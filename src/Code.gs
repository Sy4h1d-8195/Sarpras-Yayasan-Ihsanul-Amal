/**
 * SISTEM SARPRAS – YAYASAN IHSANUL AMAL (v2)
 * LINK GURU  : URL                       -> hanya form laporan kerusakan
 * LINK ADMIN : URL?page=admin&k=KUNCI    -> dasbor, kelola inventaris, proses laporan, kop surat
 * Jalankan fungsi setup() lalu tampilkanLink() untuk melihat link di Logs.
 */
const CFG = {
  TZ: 'Asia/Makassar',
  UNITS: ['Penitipan', 'PAUD', 'SD', 'SMP', 'Boarding', 'Mesjid', 'BK', 'Manajemen'],
  KODE_AWAL: 'IA', UPDATER: 'Admin Sarpras',
  UNIT_KODE: { Penitipan: 'PNT', PAUD: 'PAU', TK: 'TK', SD: 'SD', SMP: 'SMP', Boarding: 'BDG', Mesjid: 'MSJ', BK: 'BK', Manajemen: 'MJN' },
  STATUS: ['Baru', 'Diproses', 'Selesai', 'Ditolak'],
  FOLDER_ARSIP_ID: '', // opsional: ID folder Drive untuk PDF arsip & logo
  KOP_DEFAULT: {
    yayasan: 'YAYASAN IHSANUL AMAL',
    unitText: 'Penitipan · PAUD · SD · SMP · Boarding',
    alamat: 'Jl. ………………………, Banjarmasin, Kalimantan Selatan',
    kontak: 'Telp. ………… · Email: …………',
    ketua: '………………………',
    kasarpras: '………………………',
    kota: 'Banjarmasin'
  }
};
const HDR = {
  Inventaris: ['Kode Barang', 'Nama Barang', 'Kategori', 'Merek/Tipe', 'No. Seri', 'Unit', 'Gedung', 'Ruangan/Kelas', 'Penanggung Jawab', 'Jumlah', 'Satuan', 'Kondisi', 'Status', 'Tanggal Perolehan', 'Sumber Perolehan', 'Harga Satuan (Rp)', 'Total Nilai (Rp)', 'Keterangan', 'Terakhir Diperbarui', 'Diperbarui Oleh'],
  Laporan: ['ID', 'Tanggal', 'Pelapor', 'No WA', 'Unit', 'Lokasi', 'Barang', 'Tingkat', 'Keterangan', 'Status', 'Catatan Petugas', 'Tgl Update', 'Foto (ID Drive)', 'Tanggal Pengerjaan', 'Dikerjakan Oleh'],
  Arsip: ['Dibuat', 'Periode', 'PDF', 'Doc'],
  Ruangan: ['Unit', 'Ruangan/Kelas', 'Kode Ruangan']
};
const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];

/* ---------- SETUP ---------- */
const KOL = 20;
const PIL_KEYS = ['unit', 'gedung', 'kategori', 'satuan', 'kondisi', 'status', 'sumber', 'penanganan'];
const PIL_HDR = ['Unit', 'Gedung', 'Kategori', 'Satuan', 'Kondisi', 'Status', 'Sumber Perolehan', 'Status Penanganan'];
const PIL_DEFAULT = {
  unit: ['Penitipan', 'PAUD', 'SD', 'SMP', 'Boarding', 'Mesjid', 'BK', 'Manajemen'],
  gedung: ['Gedung A', 'Gedung B', 'Gedung C', 'Aula', 'Mesjid', 'Asrama'],
  kategori: ['Furnitur', 'Elektronik', 'Alat Olahraga', 'Alat Peraga', 'Buku/Perpustakaan', 'Kendaraan', 'Perlengkapan Kebersihan', 'Lainnya'],
  satuan: ['unit', 'buah', 'set', 'pasang', 'eksemplar'],
  kondisi: ['Baik', 'Rusak Ringan', 'Rusak Berat'],
  status: ['Aktif', 'Dipinjam', 'Dalam Perbaikan', 'Dihapuskan'],
  sumber: ['Pembelian', 'Hibah', 'Wakaf', 'Donasi'],
  penanganan: ['Baru', 'Diproses', 'Selesai', 'Ditolak']
};
/** Isi tab "Daftar Pilihan" (kolom A-H). Kosong = pakai bawaan. Dipakai untuk dropdown dasbor & sheet. */
function pilihan_() {
  const out = {}; PIL_KEYS.forEach(k => out[k] = []);
  const sh = sheet_('Daftar Pilihan');
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().forEach(r => PIL_KEYS.forEach((k, i) => {
      const x = String(r[i] || '').trim(); if (x && out[k].indexOf(x) < 0) out[k].push(x);
    }));
  }
  PIL_KEYS.forEach(k => { if (!out[k].length) out[k] = PIL_DEFAULT[k].slice(); });
  return out;
}
function units_() { return pilihan_().unit; }
function barunya_(sh) { return String(sh.getRange(1, 1).getValue()) === 'Kode Barang'; }

function setup() {
  if (!props_().getProperty('SHEET_ID')) {
    const a = SpreadsheetApp.getActiveSpreadsheet();
    if (a) props_().setProperty('SHEET_ID', a.getId());
  }
  const ss = SpreadsheetApp.openById(sheetId_());
  Object.keys(HDR).forEach(n => {
    const sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HDR[n].length).setValues([HDR[n]]).setFontWeight('bold').setBackground('#d9ead3');
      sh.setFrozenRows(1);
    }
  });
  let dp = ss.getSheetByName('Daftar Pilihan') || ss.insertSheet('Daftar Pilihan');
  if (dp.getLastRow() === 0) {
    dp.getRange(1, 1, 1, 8).setValues([PIL_HDR]).setFontWeight('bold').setBackground('#d9ead3'); dp.setFrozenRows(1);
    const n = Math.max.apply(null, PIL_KEYS.map(k => PIL_DEFAULT[k].length)), rows = [];
    for (let i = 0; i < n; i++) rows.push(PIL_KEYS.map(k => PIL_DEFAULT[k][i] || ''));
    dp.getRange(2, 1, n, 8).setValues(rows);
  }
  const lp = ss.getSheetByName('Laporan');
  if (!lp.getRange(1, 13).getValue()) lp.getRange(1, 13).setValue('Foto (ID Drive)').setFontWeight('bold').setBackground('#d9ead3');
  [[14, 'Tanggal Pengerjaan'], [15, 'Dikerjakan Oleh']].forEach(h => { if (!lp.getRange(1, h[0]).getValue()) lp.getRange(1, h[0]).setValue(h[1]).setFontWeight('bold').setBackground('#d9ead3'); });
  lp.getRange('N2:N1000').setNumberFormat('dd/mm/yyyy');
  lp.getRange('D:D').setNumberFormat('@');
  const p = props_();
  if (!p.getProperty('ADMIN_PIN')) p.setProperty('ADMIN_PIN', '123456');        // GANTI!
  if (!p.getProperty('ADMIN_WA')) p.setProperty('ADMIN_WA', '6281200000000');   // GANTI! format 62…
  if (!p.getProperty('ADMIN_KEY')) p.setProperty('ADMIN_KEY', Utilities.getUuid().replace(/-/g, ''));
  if (barunya_(ss.getSheetByName('Inventaris'))) { setValidasi_(ss); assignKode_(); }
  else Logger.log('PERINGATAN: tab Inventaris masih format lama. Jalankan migrasiInventaris() atau impor file contoh.');
  tampilkanLink();
}
function setValidasi_(ss) {
  const iv = ss.getSheetByName('Inventaris'), dp = ss.getSheetByName('Daftar Pilihan');
  [['C', 'C'], ['F', 'A'], ['G', 'B'], ['K', 'D'], ['L', 'E'], ['M', 'F'], ['O', 'G']].forEach(x => {
    iv.getRange(x[0] + '2:' + x[0] + '1000').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInRange(dp.getRange(x[1] + '2:' + x[1] + '100'), true).setAllowInvalid(false).setHelpText('Pilih dari daftar.').build());
  });
  iv.getRange('J2:J1000').setDataValidation(SpreadsheetApp.newDataValidation().requireNumberGreaterThanOrEqualTo(0).setAllowInvalid(false).setHelpText('Jumlah harus bilangan ≥ 0.').build());
  iv.getRange('N2:N1000').setNumberFormat('dd/mm/yyyy'); iv.getRange('S2:S1000').setNumberFormat('dd/mm/yyyy');
  iv.getRange('P2:Q1000').setNumberFormat('"Rp" #,##0');
}
/** Ubah tab Inventaris format lama (Unit|Nama|Kategori|Jumlah|Baik|RR|RB|...) ke format baru 20 kolom. */
function migrasiInventaris() {
  const ss = SpreadsheetApp.openById(sheetId_()), old = ss.getSheetByName('Inventaris');
  if (!old || String(old.getRange(1, 1).getValue()) !== 'Unit') { Logger.log('Tab Inventaris sudah format baru atau tidak ada.'); return; }
  const v = old.getLastRow() > 1 ? old.getRange(2, 1, old.getLastRow() - 1, 10).getValues() : [];
  old.setName('Inventaris (lama)');
  const nw = ss.insertSheet('Inventaris', 0);
  nw.getRange(1, 1, 1, KOL).setValues([HDR.Inventaris]).setFontWeight('bold').setBackground('#d9ead3'); nw.setFrozenRows(1);
  const out = [], now = new Date(); let r = 2;
  v.forEach(x => {
    if (!x[0] || !x[1]) return;
    [['Baik', 4], ['Rusak Ringan', 5], ['Rusak Berat', 6]].forEach(c => {
      const j = num_(x[c[1]]); if (j < 1) return;
      out.push(['', x[1], x[2], '', '', x[0], '', x[8] || 'Umum', '', j, 'unit', c[0], 'Aktif', '', '', '', '=IF(OR(J' + r + '="",P' + r + '=""),"",J' + r + '*P' + r + ')', x[7], now, CFG.UPDATER]); r++;
    });
  });
  if (out.length) nw.getRange(2, 1, out.length, KOL).setValues(out);
  setValidasi_(ss); assignKode_();
  Logger.log('Migrasi selesai: ' + out.length + ' baris. Kode barang dibuat ulang; tab lama disimpan sebagai "Inventaris (lama)".');
}
/** Jalankan setelah deploy untuk melihat kedua link (lihat menu Executions/Logs). */
function tampilkanLink() {
  const u = ScriptApp.getService().getUrl(), k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  Logger.log('LINK GURU (laporan kerusakan): ' + u);
  Logger.log('LINK ADMIN (dasbor): ' + u + '?page=admin&k=' + k);
  Logger.log('Laporan bulanan: ' + u + '?page=bulanan&k=' + k);
}

/* ---------- ROUTING ---------- */
function doGet(e) {
  const prm = (e && e.parameter) || {};
  const page = prm.page || 'lapor';
  const admin = ['admin', 'dashboard', 'bulanan'].indexOf(page) >= 0;
  const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (admin && (!key || prm.k !== key))
    return HtmlService.createHtmlOutput('<meta name="viewport" content="width=device-width"><p style="font:16px system-ui;padding:24px">Akses ditolak. Halaman ini khusus admin.</p>').setTitle('Akses ditolak');
  const file = page === 'bulanan' ? 'Bulanan' : admin ? 'Dashboard' : 'Lapor';
  const t = HtmlService.createTemplateFromFile(file);
  t.url = ScriptApp.getService().getUrl(); t.key = admin ? key : ''; t.cfg = CFG; t.pdf = false;
  t.kop = kop_(); t.units = admin ? [] : units_();
  t.pre = (page === 'lapor' && prm.kode) ? JSON.stringify(lookupKode_(prm.kode)).replace(/</g, '\\u003c') : 'null';
  if (page === 'bulanan') t.d = dataBulanan_(prm.periode || Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM'));
  return t.evaluate().setTitle('Sarpras – ' + t.kop.yayasan)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------- HELPER ---------- */
function props_() { return PropertiesService.getScriptProperties(); }
/** ID spreadsheet disimpan di Script properties (SHEET_ID), bukan di kode, agar aman untuk repo publik. */
function sheetId_() {
  const id = props_().getProperty('SHEET_ID');
  if (!id) throw new Error('SHEET_ID belum diatur. Isi di Project Settings > Script properties, atau jalankan setup() dari script yang terikat ke spreadsheet.');
  return id;
}
function sheet_(n) { return SpreadsheetApp.openById(sheetId_()).getSheetByName(n); }
function rows_(n) { const v = sheet_(n).getDataRange().getValues(); v.shift(); return v; }
function num_(x) { return Math.max(0, Math.floor(Number(x) || 0)); }
function clip_(s, n) { s = String(s == null ? '' : s).trim().slice(0, n); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function normWA_(s) {
  s = String(s || '').replace(/[\s\-().]/g, '');
  if (s.indexOf('+') === 0) s = s.slice(1);
  if (s.indexOf('0') === 0) s = '62' + s.slice(1);
  return /^628\d{7,12}$/.test(s) ? s : '';
}
function checkPin_(pin) { const r = props_().getProperty('ADMIN_PIN'); if (!r || String(pin) !== r) throw new Error('PIN salah'); }
function checkKey_(k) { const r = props_().getProperty('ADMIN_KEY'); if (!r || String(k) !== r) throw new Error('Akses ditolak'); }
function iso_(d) { return d instanceof Date ? d.toISOString() : String(d || ''); }
function cekPin(pin) { checkPin_(pin); return true; }

/* ---------- DATA ADMIN (dasbor) ---------- */
function S_(x) { return String(x == null ? '' : x); }
function dstr_(d, f) { return d instanceof Date ? Utilities.formatDate(d, CFG.TZ, f || 'yyyy-MM-dd') : S_(d); }
function getPublic(key) {
  checkKey_(key);
  const inv = [], P = pilihan_();
  rows_('Inventaris').forEach((r, i) => {
    if (!r[1] || !r[5]) return;
    const j = num_(r[9]), h = Number(r[15]) || 0;
    inv.push({ row: i + 2, kode: S_(r[0]), nama: S_(r[1]), kat: S_(r[2]), merek: S_(r[3]), seri: S_(r[4]), unit: S_(r[5]), gedung: S_(r[6]),
      ruang: S_(r[7]), pj: S_(r[8]), jml: j, satuan: S_(r[10]), kondisi: S_(r[11]), status: S_(r[12]), tgl: dstr_(r[13]), sumber: S_(r[14]),
      harga: h, total: j * h, ket: S_(r[17]), upd: dstr_(r[18], 'dd/MM/yyyy'), oleh: S_(r[19]) });
  });
  const stat = {}; CFG.STATUS.forEach(s => stat[s] = 0);
  rows_('Laporan').forEach(r => { if (r[0] && stat[r[9]] !== undefined) stat[r[9]]++; });
  return { inv: inv, stat: stat, units: P.unit, pil: P };
}

/* ---------- KELOLA INVENTARIS (PIN) ---------- */
function invRow_(d, row, kode) {
  const P = pilihan_();
  if (P.unit.indexOf(d.unit) < 0) throw new Error('Unit tidak valid');
  if (!S_(d.ruang).trim()) throw new Error('Ruangan/Kelas wajib diisi');
  if (!S_(d.nama).trim()) throw new Error('Nama barang wajib diisi');
  const jml = num_(d.jml); if (jml < 1) throw new Error('Jumlah minimal 1');
  if (P.kondisi.indexOf(d.kondisi) < 0) throw new Error('Pilih kondisi barang');
  const status = P.status.indexOf(d.status) >= 0 ? d.status : P.status[0];
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(S_(d.tgl)), tgl = m ? new Date(+m[1], +m[2] - 1, +m[3]) : '';
  const harga = Math.max(0, Number(d.harga) || 0);
  return [kode, clip_(d.nama, 120), clip_(d.kat, 60), clip_(d.merek, 80), clip_(d.seri, 60), d.unit, clip_(d.gedung, 60), clip_(d.ruang, 80),
    clip_(d.pj, 80), jml, clip_(d.satuan, 20), d.kondisi, status, tgl, clip_(d.sumber, 40), harga,
    '=IF(OR(J' + row + '="",P' + row + '=""),"",J' + row + '*P' + row + ')', clip_(d.ket, 300), new Date(), CFG.UPDATER];
}

/* Kode barang: IA-UNIT-RUANGAN-JENIS-NOMOR, contoh IA-SD-K3A-MJ-001 */
function kodePrefix_(unit) { return CFG.UNIT_KODE[unit] || String(unit).replace(/[^A-Za-z0-9]/g, '').slice(0, 3).toUpperCase(); }
function kodeSeq_(v) { const m = /^(.+)-(\d+)$/.exec(String(v)); return m ? { p: m[1], n: +m[2] } : null; }
function pad_(n, l) { return ('000' + n).slice(-l); }
function loadMaster_() {
  const sh = sheet_('Ruangan'), m = { map: {}, used: {}, add: [] };
  if (!sh) throw new Error('Tab "Ruangan" belum ada. Jalankan fungsi setup.');
  const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues() : [];
  v.forEach(r => {
    if (r[0] && r[1] && r[2]) {
      const k = String(r[2]).toUpperCase();
      m.map[r[0] + '|' + String(r[1]).trim().toLowerCase()] = k;
      (m.used[r[0]] = m.used[r[0]] || {})[k] = 1;
    }
  });
  return m;
}
function deriveRuang_(nama) {
  const s = String(nama).trim(), mm = /^(?:kelas|kls)\s*([0-9A-Za-z]+)$/i.exec(s);
  if (mm) return ('K' + mm[1].toUpperCase()).slice(0, 6);
  const w = s.toUpperCase().replace(/[^A-Z0-9 ]/g, ' ').split(/\s+/).filter(Boolean);
  if (!w.length) return 'UM';
  return (w.length > 1 ? w.map(x => x[0]).join('') : w[0].slice(0, 3)).slice(0, 6);
}
function ruangKode_(m, unit, nama, pref, simpan) {
  const key = unit + '|' + String(nama).trim().toLowerCase();
  if (m.map[key]) return m.map[key];
  const base = String(pref || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 6) || deriveRuang_(nama);
  const used = m.used[unit] = m.used[unit] || {}; let k = base, i = 2;
  while (used[k]) { k = base.slice(0, 5) + i; i++; }
  if (simpan) { used[k] = 1; m.map[key] = k; m.add.push([unit, String(nama).trim(), k]); }
  return k;
}
function saveMaster_(m) {
  if (!m.add.length) return;
  const sh = sheet_('Ruangan'); sh.getRange(sh.getLastRow() + 1, 1, m.add.length, 3).setValues(m.add); m.add = [];
}
/** Kode jenis dari nama barang: Meja → MJ, Komputer → KMP, Karpet → KRP. Bisa diubah di form. */
function jenisKode_(nama, pref) {
  const p = String(pref || '').toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 4);
  if (p) return p;
  const w = String(nama).toUpperCase().replace(/[^A-Z0-9 ]/g, ' ').split(/\s+/).filter(Boolean)[0] || 'BRG';
  if (w.length <= 3) return w;
  return (w[0] + w.slice(1).replace(/[AIUEO]/g, '')).slice(0, 3);
}
function fullPrefix_(unit, kr, kj) { return CFG.KODE_AWAL + '-' + kodePrefix_(unit) + '-' + kr + '-' + kj; }
function maxSeq_(pre) {
  const sh = sheet_('Inventaris'), last = sh.getLastRow(); let max = 0;
  if (last > 1) sh.getRange(2, 1, last - 1, 1).getValues().forEach(v => { const k = kodeSeq_(v[0]); if (k && k.p === pre) max = Math.max(max, k.n); });
  return max;
}
/** Pratinjau kode untuk form tambah (tidak menyimpan). */
function getKodePreview(key, unit, ruang, nama, prefR, prefJ) {
  checkKey_(key);
  if (units_().indexOf(unit) < 0 || !S_(ruang).trim()) return null;
  const kr = ruangKode_(loadMaster_(), unit, ruang, prefR, false), kj = jenisKode_(nama || 'Barang', prefJ), pre = fullPrefix_(unit, kr, kj);
  return { kr: kr, kj: kj, next: pre + '-' + pad_(maxSeq_(pre) + 1, 3) };
}
function barisBaru_(sh) {
  const last = sh.getLastRow(); if (last < 2) return 2;
  const a = sh.getRange(2, 1, last - 1, 2).getValues();
  for (let i = 0; i < a.length; i++) if (!a[i][0] && !a[i][1]) return i + 2;
  return last + 1;
}
function addInventaris(pin, d) {
  checkPin_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_('Inventaris'), m = loadMaster_(), row = barisBaru_(sh);
    const kr = ruangKode_(m, d.unit, d.ruang, d.kodeRuang, true), pre = fullPrefix_(d.unit, kr, jenisKode_(d.nama, d.kodeJenis));
    const kode = pre + '-' + pad_(maxSeq_(pre) + 1, 3);
    sh.getRange(row, 1, 1, KOL).setValues([invRow_(d, row, kode)]); saveMaster_(m); return kode;
  } finally { lock.releaseLock(); }
}
/** Isi kode untuk barang yang belum punya kode. */
function assignKode(pin) { checkPin_(pin); return assignKode_(); }
function assignKode_() {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_('Inventaris'), last = sh.getLastRow(); if (last < 2 || !barunya_(sh)) return 0;
    const v = sh.getRange(2, 1, last - 1, 8).getValues(), max = {}, m = loadMaster_(); let n = 0;
    v.forEach(r => { const k = kodeSeq_(r[0]); if (k) max[k.p] = Math.max(max[k.p] || 0, k.n); });
    v.forEach(r => {
      if (!r[0] && r[1] && r[5]) {
        const pre = fullPrefix_(r[5], ruangKode_(m, r[5], r[7] || 'Umum', '', true), jenisKode_(r[1], ''));
        max[pre] = (max[pre] || 0) + 1; r[0] = pre + '-' + pad_(max[pre], 3); n++;
      }
    });
    if (n) { sh.getRange(2, 1, v.length, 1).setValues(v.map(r => [r[0]])); saveMaster_(m); }
    return n;
  } finally { lock.releaseLock(); }
}
/** Cari barang dari kode (dipakai saat QR label di-scan). */
function lookupKode_(raw) {
  const full = String(raw || '').toUpperCase().replace(/[^A-Z0-9\/-]/g, '').slice(0, 40), base = full.split('/')[0];
  if (!base) return null;
  const r = rows_('Inventaris').filter(x => String(x[0]) === base)[0];
  return r ? { kode: full, unit: String(r[5]), ruang: String(r[7] || ''), nama: String(r[1]) } : null;
}
function verifyRow_(sh, row, orig) {
  if (row < 2 || row > sh.getLastRow()) throw new Error('Baris tidak ditemukan, muat ulang halaman.');
  const v = sh.getRange(row, 1, 1, 6).getValues()[0];
  const ok = orig.kode ? String(v[0]) === String(orig.kode) : (String(v[1]) === String(orig.nama) && String(v[5]) === String(orig.unit));
  if (!ok) throw new Error('Data sudah berubah, muat ulang halaman.');
  return String(v[0]);
}
function updateInventaris(pin, row, orig, d) {
  checkPin_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { const sh = sheet_('Inventaris'), kode = verifyRow_(sh, row, orig); sh.getRange(row, 1, 1, KOL).setValues([invRow_(d, row, kode)]); return true; }
  finally { lock.releaseLock(); }
}
function deleteInventaris(pin, row, orig) {
  checkPin_(pin);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try { const sh = sheet_('Inventaris'); verifyRow_(sh, row, orig); sh.deleteRow(row); return true; }
  finally { lock.releaseLock(); }
}

/* ---------- FORM LAPORAN (guru) ---------- */
function submitLaporan(d) {
  const wa = normWA_(d.wa);
  if (!d.nama || !wa || units_().indexOf(d.unit) < 0 || !d.lokasi || !d.barang || !d.ket)
    throw new Error('Data belum lengkap atau nomor WhatsApp tidak valid.');
  const tingkat = ['Ringan', 'Berat', 'Mendesak'].indexOf(d.tingkat) >= 0 ? d.tingkat : 'Ringan';
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const now = new Date();
    const id = 'LK-' + Utilities.formatDate(now, CFG.TZ, 'yyMMdd') + '-' + Utilities.getUuid().slice(0, 4).toUpperCase();
    const fotoId = saveFoto_(id, d.foto);
    sheet_('Laporan').appendRow([id, now, clip_(d.nama, 80), wa, d.unit, clip_(d.lokasi, 120), clip_(d.barang, 120),
      tingkat, clip_(d.ket, 1000), 'Baru', '', now, fotoId]);
    const adm = props_().getProperty('ADMIN_WA') || '';
    const msg = '*LAPORAN KERUSAKAN ' + id + '*\nUnit: ' + d.unit + '\nLokasi: ' + clip_(d.lokasi, 120) +
      '\nBarang: ' + clip_(d.barang, 120) + '\nTingkat: ' + tingkat + '\nPelapor: ' + clip_(d.nama, 80) + ' (' + wa + ')';
    return { id: id, waLink: adm ? 'https://wa.me/' + adm + '?text=' + encodeURIComponent(msg) : '' };
  } finally { lock.releaseLock(); }
}

/* ---------- STATUS LAPORAN UNTUK GURU (cari lewat No. WA) ---------- */
function cekLaporan(wa) {
  const n = normWA_(wa);
  if (!n) throw new Error('Nomor WhatsApp tidak valid.');
  const cache = CacheService.getScriptCache(), k = 'thr' + Math.floor(Date.now() / 60000), c = +(cache.get(k) || 0);
  if (c > 60) throw new Error('Terlalu banyak permintaan, coba lagi sebentar.');
  cache.put(k, String(c + 1), 120);
  return rows_('Laporan').filter(r => r[0] && String(r[3]) === n).reverse().slice(0, 30).map(r => ({
    id: r[0], tgl: iso_(r[1]), unit: r[4], lokasi: r[5], barang: r[6], tingkat: r[7],
    status: r[9] || 'Baru', catatan: r[10] || '', upd: iso_(r[11]), tglKerja: dstr_(r[13]), pekerja: S_(r[14])
  }));
}

/* ---------- FOTO KERUSAKAN ---------- */
function fotoFolder_() {
  const p = props_(), id = p.getProperty('FOTO_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const parent = CFG.FOLDER_ARSIP_ID ? DriveApp.getFolderById(CFG.FOLDER_ARSIP_ID) : DriveApp.getRootFolder();
  const f = parent.createFolder('Foto Kerusakan Sarpras'); p.setProperty('FOTO_FOLDER', f.getId()); return f;
}
function saveFoto_(laporanId, dataUrl) {
  if (!dataUrl) return '';
  const m = /^data:image\/jpeg;base64,([A-Za-z0-9+\/=]+)$/.exec(dataUrl);
  if (!m) throw new Error('Foto harus berformat gambar JPG.');
  const bytes = Utilities.base64Decode(m[1]);
  if (bytes.length > 1500000) throw new Error('Ukuran foto terlalu besar (maks 1,5 MB).');
  if ((bytes[0] & 255) !== 255 || (bytes[1] & 255) !== 216) throw new Error('File foto tidak valid.');
  return fotoFolder_().createFile(Utilities.newBlob(bytes, 'image/jpeg', laporanId + '.jpg')).getId();
}
/** Ambil foto (data URL) untuk admin. Hanya file yang tercatat di tab Laporan yang boleh dibaca. */
function getFoto(pin, fileId) {
  checkPin_(pin);
  if (!rows_('Laporan').some(r => String(r[12]) === String(fileId))) throw new Error('Foto tidak ditemukan');
  const b = DriveApp.getFileById(fileId).getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

/* ---------- PANTAU & PROSES LAPORAN (PIN) ---------- */
function getLaporan(pin) {
  checkPin_(pin);
  return rows_('Laporan').filter(r => r[0]).map(r => ({
    id: r[0], tgl: iso_(r[1]), nama: r[2], wa: String(r[3]), unit: r[4], lokasi: r[5], barang: r[6],
    tingkat: r[7], ket: r[8], status: r[9] || 'Baru', catatan: r[10] || '', upd: iso_(r[11]), foto: String(r[12] || ''), tglKerja: dstr_(r[13]), pekerja: S_(r[14])
  })).reverse();
}
function updateLaporan(pin, id, status, catatan, tglKerja, pekerja) {
  checkPin_(pin);
  if (CFG.STATUS.indexOf(status) < 0) throw new Error('Status tidak valid');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_('Laporan'), ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
    for (let i = 1; i < ids.length; i++) if (ids[i][0] === id) {
      const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(S_(tglKerja));
      sh.getRange(i + 1, 10, 1, 3).setValues([[status, clip_(catatan, 500), new Date()]]);
      sh.getRange(i + 1, 14, 1, 2).setValues([[m ? new Date(+m[1], +m[2] - 1, +m[3]) : '', clip_(pekerja, 100)]]); return true;
    }
    throw new Error('Laporan tidak ditemukan');
  } finally { lock.releaseLock(); }
}

/* ---------- KOP SURAT: teks & gambar ---------- */
function kop_() {
  let s = {}; try { s = JSON.parse(props_().getProperty('KOP') || '{}'); } catch (e) {}
  const k = {}; Object.keys(CFG.KOP_DEFAULT).forEach(f => k[f] = s[f] || CFG.KOP_DEFAULT[f]);
  k.logoL = logo_('L'); k.logoR = logo_('R');
  return k;
}
function logo_(side) {
  const id = props_().getProperty('LOGO_' + side); if (!id) return '';
  try { const b = DriveApp.getFileById(id).getBlob(); return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()); }
  catch (e) { return ''; }
}
function getKop(pin) { checkPin_(pin); return kop_(); }
function saveKop(pin, k) {
  checkPin_(pin);
  const o = {}; Object.keys(CFG.KOP_DEFAULT).forEach(f => { o[f] = String(k[f] || '').trim().slice(0, 150); });
  props_().setProperty('KOP', JSON.stringify(o)); return true;
}
function uploadLogo(pin, side, dataUrl) {
  checkPin_(pin);
  if (side !== 'L' && side !== 'R') throw new Error('Sisi logo tidak valid');
  const m = /^data:(image\/(?:png|jpeg|webp|gif));base64,([A-Za-z0-9+\/=]+)$/.exec(dataUrl || '');
  if (!m) throw new Error('Format gambar harus PNG/JPG/WEBP/GIF');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 1500000) throw new Error('Ukuran gambar maksimal 1,5 MB');
  hapusLogo(pin, side);
  const f = (CFG.FOLDER_ARSIP_ID ? DriveApp.getFolderById(CFG.FOLDER_ARSIP_ID) : DriveApp.getRootFolder())
    .createFile(Utilities.newBlob(bytes, m[1], 'kop-logo-' + side));
  props_().setProperty('LOGO_' + side, f.getId()); return dataUrl;
}
function hapusLogo(pin, side) {
  checkPin_(pin);
  const p = props_(), id = p.getProperty('LOGO_' + side);
  if (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (e) {} p.deleteProperty('LOGO_' + side); }
  return true;
}

/* ---------- LAPORAN BULANAN ---------- */
function fmtRp_(n) { return String(Math.round(n)).replace(/\B(?=(\d{3})+(?!\d))/g, '.'); }
function dataBulanan_(per) {
  const m = /^(\d{4})-(\d{2})$/.test(per) ? per : Utilities.formatDate(new Date(), CFG.TZ, 'yyyy-MM');
  const y = +m.slice(0, 4), mo = +m.slice(5, 7), UL = units_();
  const inv = {}; UL.forEach(u => inv[u] = { unit: u, total: 0, baik: 0, rr: 0, rb: 0, nilai: 0 });
  const det = []; let tn = 0;
  rows_('Inventaris').forEach(r => {
    const u = inv[r[5]]; if (!u || !r[1] || String(r[12]) === 'Dihapuskan') return;
    const j = num_(r[9]), k = String(r[11]), nl = j * (Number(r[15]) || 0);
    u.total += j; u.nilai += nl; tn += nl;
    if (k === 'Baik') u.baik += j; else if (k === 'Rusak Ringan') u.rr += j; else if (k === 'Rusak Berat') u.rb += j;
    if (k === 'Rusak Ringan' || k === 'Rusak Berat')
      det.push({ unit: r[5], ruang: String(r[7] || '-'), barang: r[1], rr: k === 'Rusak Ringan' ? j : 0, rb: k === 'Rusak Berat' ? j : 0, status: String(r[12] || '') });
  });
  const lap = rows_('Laporan').filter(r => r[0] && r[1] instanceof Date && Utilities.formatDate(r[1], CFG.TZ, 'yyyy-MM') === m)
    .map(r => ({ id: r[0], tgl: Utilities.formatDate(r[1], CFG.TZ, 'dd/MM/yyyy'), unit: r[4], barang: r[6], tingkat: r[7], status: r[9] || 'Baru' }));
  const now = new Date();
  return { periodeKey: m, periode: BULAN[mo - 1] + ' ' + y,
    tanggal: Utilities.formatDate(now, CFG.TZ, 'd') + ' ' + BULAN[+Utilities.formatDate(now, CFG.TZ, 'M') - 1] + ' ' + Utilities.formatDate(now, CFG.TZ, 'yyyy'),
    rekap: UL.map(u => { const o = inv[u]; o.nilaiTxt = fmtRp_(o.nilai); return o; }), totalNilaiTxt: fmtRp_(tn), det: det, lap: lap };
}
function simpanArsip(pin, periode) {
  checkPin_(pin);
  const t = HtmlService.createTemplateFromFile('Bulanan');
  t.cfg = CFG; t.kop = kop_(); t.url = ''; t.key = ''; t.pdf = true; t.d = dataBulanan_(periode);
  const pdf = Utilities.newBlob(t.evaluate().getContent(), 'text/html', 'laporan.html').getAs('application/pdf')
    .setName('Laporan Sarpras ' + t.d.periode + '.pdf');
  const f = (CFG.FOLDER_ARSIP_ID ? DriveApp.getFolderById(CFG.FOLDER_ARSIP_ID) : DriveApp.getRootFolder()).createFile(pdf);
  sheet_('Arsip').appendRow([new Date(), t.d.periode, f.getUrl(), '']);
  return f.getUrl();
}
