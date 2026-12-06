# Sistem Sarpras – Yayasan Ihsanul Amal

Aplikasi web berbasis **Google Apps Script + Google Sheets** untuk mengelola sarana dan prasarana yayasan:
inventaris, laporan kerusakan dari guru, pelacakan proses perbaikan, label kode barang (QR), dan laporan bulanan berkop surat.
Unit: Penitipan, PAUD, SD, SMP, Boarding, Mesjid, BK, Manajemen (dapat diubah di tab *Daftar Pilihan*).

> Aplikasi berjalan di Google (Apps Script), bukan di GitHub Pages. Repositori ini menyimpan **kode sumbernya**
> agar mudah dikelola versinya, dibagikan, dan dipasang di akun Google sekolah lain.

## Fitur
| Halaman | Pengguna | Fungsi |
|---|---|---|
| Form laporan kerusakan (`URL`) | Guru | Lapor + foto, cek status lewat No. WA, lihat jadwal & pelaksana perbaikan |
| Dasbor admin (`URL?page=admin&k=KUNCI`) | Admin | Ringkasan aset, kelola inventaris (20 kolom), cetak label QR, proses laporan, atur kop surat |
| Laporan bulanan (`URL?page=bulanan&k=KUNCI`) | Admin | Rekap per unit, nilai aset, barang rusak, laporan masuk, cetak / simpan PDF |

## Struktur repositori
```
src/
  Code.gs          # logika server (Sheets, Drive, kode barang, API untuk halaman)
  Dashboard.html   # dasbor admin
  Lapor.html       # halaman guru
  Bulanan.html     # laporan bulanan + kop surat
  appsscript.json  # konfigurasi proyek Apps Script
docs/
  contoh_inventaris_sekolah.xlsx   # contoh format data inventaris
.clasp.json.example
```

## Pemasangan

### Cara A – salin manual (tanpa alat tambahan)
1. Buat Google Sheet baru → **Ekstensi → Apps Script**.
2. Buat file `Code.gs` dan tiga file HTML bernama `Dashboard`, `Lapor`, `Bulanan`; salin isi dari folder `src/`.
3. (Opsional) Di **Project Settings** centang *Show "appsscript.json"* dan samakan isinya.
4. Jalankan fungsi **`setup`** dan setujui izin (Spreadsheet & Drive).
5. **Project Settings → Script properties**: ubah `ADMIN_PIN` dan `ADMIN_WA` (format `62812…`). `SHEET_ID` dan `ADMIN_KEY` terisi otomatis.
6. **Deploy → New deployment → Web app**: *Execute as* **Me**, *Who has access* **Anyone**.
7. Jalankan **`tampilkanLink`**, lihat **Execution log** untuk link guru dan link admin.

### Cara B – dengan [clasp](https://github.com/google/clasp)
```bash
npm i -g @google/clasp && clasp login
# di Apps Script: buat proyek (atau pakai yang ada), salin Script ID
cp .clasp.json.example .clasp.json   # isi scriptId
clasp push
```
Lanjutkan dari langkah 4 di atas. Jika script tidak terikat ke spreadsheet, isi properti `SHEET_ID` secara manual.

## Format data
- Tab **Inventaris** (20 kolom): Kode Barang, Nama Barang, Kategori, Merek/Tipe, No. Seri, Unit, Gedung, Ruangan/Kelas,
  Penanggung Jawab, Jumlah, Satuan, Kondisi, Status, Tanggal Perolehan, Sumber Perolehan, Harga Satuan, Total Nilai,
  Keterangan, Terakhir Diperbarui, Diperbarui Oleh. Contoh: `docs/contoh_inventaris_sekolah.xlsx`.
- Tab **Daftar Pilihan**: isi dropdown (Unit, Gedung, Kategori, Satuan, Kondisi, Status, Sumber Perolehan, Status Penanganan).
- Tab **Laporan**, **Ruangan**, **Arsip**: dibuat otomatis oleh `setup`.
- Kode barang: `IA-UNIT-RUANGAN-JENIS-NOMOR`, contoh `IA-SD-K3A-MJ-001`.
- Tab Inventaris format lama? Jalankan `migrasiInventaris()`.

## Keamanan – baca sebelum membuat repo publik
- **Jangan commit** PIN, nomor WA admin, kunci admin, atau ID spreadsheet. Semuanya disimpan di *Script properties* (di luar kode).
- **Link admin berisi kunci rahasia** (`k=`): jangan dibagikan ke guru dan jangan ditulis di README/issue.
- Halaman guru bisa dibuka siapa saja yang punya link; status laporan dicari lewat No. WA, jadi hanya data laporan sendiri yang tampil.
- Data sekolah (spreadsheet, foto, PDF) tidak boleh masuk repositori. `.gitignore` sudah menolak `.pdf` dan `.clasp.json`.
- Ganti PIN bawaan (`123456`) segera setelah `setup`.

## Kustomisasi
- Teks dan logo kop surat: dasbor admin → **Laporan → Kop Surat**.
- Awalan kode (`IA`), kode unit, zona waktu: bagian `CFG` di `src/Code.gs`.

## Lisensi
Belum ditentukan. Tambahkan berkas `LICENSE` sesuai kebutuhan sebelum repositori dipublikasikan.
