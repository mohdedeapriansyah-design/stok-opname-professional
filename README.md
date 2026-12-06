# KOMPER AUTO — Automated Stock Reconciliation System

Aplikasi web untuk mengotomatisasi **Stock Opname** dan **Komper Virtual** dari file Excel. Aplikasi ini menggantikan VLOOKUP / INDEX MATCH manual. Ia mencocokkan kode produk, mengisi **HASIL SO** dan **NOMINAL SO** langsung ke template asli, lalu membuat laporan audit tentang asal setiap angka.

Semua pemrosesan berjalan **lokal di browser**. File stok tidak pernah dikirim ke server mana pun.

---

## 1. Menjalankan aplikasi

### Cara A — VS Code + Live Server (disarankan)
1. Ekstrak ZIP, lalu buka folder `komper-auto` di VS Code (**File → Open Folder**).
2. Pasang ekstensi **Live Server** (Ritwick Dey). VS Code akan menawarkannya otomatis karena sudah tercantum di `.vscode/extensions.json`.
3. Klik kanan `index.html`, lalu pilih **Open with Live Server**. Aplikasi terbuka di `http://127.0.0.1:5500`.

Dengan cara ini pemrosesan berjalan di **Web Worker**, sehingga browser tidak membeku walaupun file berisi puluhan ribu SKU.

### Cara B — buka langsung
Klik dua kali `index.html`. Aplikasi tetap berfungsi penuh, tetapi browser memblokir Web Worker untuk alamat `file://`. Akibatnya pemrosesan berjalan bertahap di thread utama (indikator di sidebar menunjukkan "thread utama"). Untuk file sangat besar, gunakan Cara A.

### Cara C — server lain (tanpa biaya)
Gunakan server statis apa pun, misalnya `python -m http.server 8080` atau `npx serve`. Bisa juga dengan mengunggah folder ke GitHub Pages / Netlify / Cloudflare Pages (gratis). Aplikasi ini tidak membutuhkan backend.

### Android
- **Lewat jaringan lokal:** jalankan Live Server di laptop, lalu dari HP (Wi-Fi yang sama) buka `http://<IP-laptop>:5500`. Agar bisa diakses dari HP, aktifkan `"liveServer.settings.host": "0.0.0.0"` (sudah diatur di `.vscode/settings.json`).
- **Lewat hosting gratis** (GitHub Pages dll.): buka URL-nya di Chrome Android. File Excel dipilih dari penyimpanan HP, dan hasil diunduh ke folder Download.
- Di layar sempit, tabel hasil otomatis berubah menjadi kartu dan menu menjadi drawer (tombol ☰).

---

## 2. Cara pakai

1. **Upload File**
   - *Template Komper* (`.xlsx` / `.xlsm`): semua sheet brand (WARDAH, MAKE OVER, EMINA, KAHF, …) dibaca otomatis. Header (KODE ITEM, NAMA PRODUK, PRICELIST MT, HASIL SO, NOMINAL SO, KANTOR, SELISIH) dideteksi di baris mana pun. Sheet tanpa header tersebut (mis. REKAP) dilewati.
   - *File Hasil SO* (`.xlsx` / `.xls` / `.csv`, bisa banyak): kolom `productOdooCode`, `productSapCode`, `productName`, `qtyFix` dideteksi otomatis walau urutan atau posisinya berbeda.
   - Setiap file langsung divalidasi. File rusak, terenkripsi, atau formatnya salah ditolak dengan pesan jelas. File identik (isi sama) yang diunggah dua kali juga ditolak.
2. **Proses Komper**: klik *Proses Komper*. Progress bar menampilkan tahapan, dan tombol *Batalkan* menghentikan proses kapan saja. Bila kombinasi file dan pengaturan yang sama pernah diproses, aplikasi meminta konfirmasi dulu.
3. **Dashboard**: total SKU, hasil Odoo/SAP, SKU tidak ditemukan, duplikat, yang perlu diperiksa, total Qty Fix, dan total Nominal SO.
4. **Hasil Pencocokan**: preview dengan filter *Semua / Odoo cocok / SAP cocok / Tidak ditemukan / Duplikat / Perlu pemeriksaan*, pencarian, dan filter sheet. Klik baris untuk melihat audit lengkap.
5. **Analisa Masalah**: 12 kategori masalah wajib (plus 5 tambahan), masing-masing dengan penyebab dan daftar item.
6. **Unduh Excel**: menghasilkan template asli yang sudah terisi, ditambah 4 sheet laporan.
7. **Riwayat Proses**: tersimpan di IndexedDB perangkat ini. File hasil bisa diunduh ulang dari sini.

---

## 3. Aturan pencocokan

| Prioritas | Kunci | Normalisasi |
|---|---|---|
| 1 | `productOdooCode` ↔ KODE ITEM | spasi dibuang, huruf besar, `.0` dibuang; kode numerik tanpa nol di depan (`08477` = `8477`, `0009` = `9`) |
| 2 | `productSapCode` ↔ KODE ITEM | **kode utuh, tidak pernah dipotong** (`4000103297` tetap `4000103297`); notasi ilmiah dikembalikan; nol di depan format ALPHA SAP diabaikan saat membandingkan (bisa dimatikan) |
| 3 | Nama produk | **hanya saran**: tidak pernah mengisi HASIL SO. Dibedakan: sama persis, beda penulisan, beda ukuran, beda warna/varian, tidak ditemukan |

- **Qty** diambil **hanya** dari `qtyFix`. `qtyAbsoluteDifference`, `qtyOnHand`, dan `qtyAvailable` tidak pernah dipakai, kecuali Anda mengubahnya di Pengaturan (aplikasi akan menampilkan peringatan).
- `qtyFix = 0` dianggap hasil valid. `qtyFix` kosong/teks/negatif membuat status menjadi *Perlu pemeriksaan* dan HASIL SO tidak diisi.
- **Duplikat** (kode sama muncul >1 kali di file SO, atau KODE ITEM ganda di template) ditandai dan HASIL SO **tidak diisi**. Opsi *Jumlahkan qtyFix* tersedia untuk SO multi-lokasi/rak.
- Nilai asli setiap kode disimpan untuk audit.
- **NOMINAL SO = HASIL SO × PRICELIST MT**, hanya dihitung bila HASIL SO valid.

Warna status: 🟢 hijau = cocok Odoo · 🔵 biru = cocok SAP · 🟡 kuning = perlu pemeriksaan · 🔴 merah = tidak ditemukan / duplikat.

---

## 4. Export Excel — bagaimana template dipertahankan

Library SheetJS versi gratis **tidak** mampu menulis ulang style template (warna, font, lebar kolom, dll.). Karena itu `export-engine.js` **tidak menulis ulang workbook**. Ia membuka file `.xlsx` sebagai ZIP (JSZip) dan menyunting XML **hanya** pada sel HASIL SO dan NOMINAL SO di baris yang berhasil dicocokkan. Semua bagian lain file tetap byte-per-byte sama: warna header, font, lebar kolom, tinggi baris, urutan sheet, merge, freeze pane, rumus lain (SELISIH, TOTAL, REKAP), format angka/Rupiah, validasi data, gambar, dan makro `.xlsm`.

Perubahan teknis yang tetap terjadi, dan selalu dilaporkan sebagai peringatan (tidak pernah diam-diam):
- `fullCalcOnLoad` diaktifkan agar Excel menghitung ulang rumus (SELISIH, TOTAL, REKAP) saat file dibuka.
- Bila sel HASIL SO berisi rumus lama (mis. VLOOKUP), rumus diganti nilai. Bisa juga diatur *jangan timpa* di Pengaturan. Bila ada rumus yang dihapus, `calcChain.xml` (cache urutan hitung) ikut dihapus, dan Excel membuatnya ulang otomatis.
- Rumus *shared* di kolom HASIL SO yang induknya diisi diubah menjadi nilai untuk seluruh grupnya (agar file tidak rusak).
- NOMINAL SO: mode *otomatis* mempertahankan rumus `=D*C` yang sudah ada (hanya nilai cache-nya yang diperbarui). Bila belum ada rumus, aplikasi menulis nilai. Mode *selalu nilai* dan *selalu rumus* juga tersedia.
- Style baru untuk sheet laporan hanya **ditambahkan di akhir** `styles.xml`. Style yang sudah ada tidak diubah.

Template `.xls` (Excel 97-2003) tidak dapat disunting tanpa kehilangan format. Aplikasi menolaknya dan meminta Anda menyimpannya sebagai `.xlsx` terlebih dahulu.

**Sheet tambahan** (selalu di urutan paling akhir):

| Sheet | Isi |
|---|---|
| ANALISA KOMPER | ringkasan, rekap per brand, 17 kategori masalah + penyebab, detail masalah |
| SKU TIDAK DITEMUKAN | A. SKU template yang tidak ada di file SO · B. produk SO yang tidak ada di template |
| SKU DUPLIKAT | setiap grup kode duplikat (file SO & template), lokasi, qty, tindakan |
| AUDIT PENCOCOKAN | per SKU: kode asli template, kode normalisasi, kode Odoo/SAP sumber, nama sumber, Qty Fix, file/sheet/baris sumber, metode, status, apakah ditulis, keterangan |

Bila template sudah memiliki sheet dengan nama yang sama (mis. file hasil diproses ulang), sheet baru diberi akhiran ` (2)`.

---

## 5. Pengaturan

| Pengaturan | Default |
|---|---|
| Kolom kuantitas | `qtyFix` |
| Kode SAP: abaikan nol di depan saat membandingkan | aktif |
| Kode duplikat | tandai & kosongkan |
| Kode cocok tetapi nama beda varian | tetap isi, status kuning |
| SKU template tidak ada di file SO | biarkan kosong |
| Ambang kemiripan nama (saran) | 0,6 |
| Penulisan NOMINAL SO | otomatis |
| HASIL SO berisi rumus | ganti dengan nilai |
| SheetJS dari CDN | aktif |
| Simpan file hasil di Riwayat | aktif |

---

## 6. SheetJS & mode offline

- Aplikasi mencoba memuat SheetJS dari `vendor/xlsx.full.min.js`, lalu dari CDN resmi (`cdn.sheetjs.com`). CDN hanya dipakai untuk mengunduh library. **File Anda tidak dikirim.**
- Agar 100% offline, unduh `xlsx.full.min.js` dari <https://cdn.sheetjs.com/> dan letakkan di folder `vendor/`.
- Tanpa SheetJS, pembaca bawaan (JSZip) tetap menangani `.xlsx`, `.xlsm`, dan `.csv`. Hanya `.xls` lama yang memerlukan SheetJS.
- Template selalu dibaca dengan pembaca bawaan, agar alamat sel identik dengan mesin export.

---

## 7. Struktur project

```
komper-auto/
├── index.html            antarmuka (7 menu)
├── style.css             tampilan (navy/putih/abu-abu, responsif)
├── app.js                UI, upload, Worker runner, dashboard, filter, riwayat (IndexedDB), pengaturan
├── excel-engine.js       pembaca Excel (SheetJS + OOXML bawaan), validasi file, deteksi header
├── normalization.js      normalisasi Odoo / SAP / angka / nama produk
├── matching-engine.js    pencocokan bertingkat, qtyFix, duplikat, nominal
├── analysis-engine.js    statistik dashboard & 17 kategori masalah
├── export-engine.js      penyuntingan XML template + 4 sheet laporan
├── worker.js             Web Worker
├── vendor/jszip.min.js   JSZip 3.x (MIT)
├── samples/              template & file SO contoh (memuat 7 kasus uji wajib)
└── tests/
    ├── run-tests.js          60 uji otomatis (Node.js 18+, tanpa npm install)
    ├── run-edge-tests.js     uji template sulit (rumus shared, calcChain, mode rumus)
    ├── verify_export.py      verifikasi independen dengan openpyxl
    └── generate_samples.py   pembuat file contoh
```

Setiap mesin bersifat modular: bisa dipakai di browser, Web Worker, maupun Node.js (`require`).

---

## 8. Pengujian

```bash
node tests/run-tests.js          # 7 kasus wajib + normalisasi + header + export + performa 30.000 SKU
node tests/run-edge-tests.js     # template dengan rumus shared/calcChain
python tests/verify_export.py    # (opsional, butuh openpyxl) bandingkan style/lebar/tinggi/rumus
```

Hasil export contoh tersimpan di `tests/output/` untuk dibuka di Excel.

| Kasus wajib | Hasil |
|---|---|
| 1. Odoo `08477` ↔ template `8477` | cocok via Odoo, HASIL SO 5 (dari qtyFix, bukan qtyOnHand 9) |
| 2. Odoo kosong, SAP `4000103297` | cocok via SAP, 2 × Rp142.000 = Rp284.000 |
| 3. Odoo & SAP kosong | masuk pemeriksaan manual |
| 4. Kode tidak ditemukan | masuk sheet SKU TIDAK DITEMUKAN |
| 5. SAP duplikat | ditandai DUPLIKAT, HASIL SO tidak diisi |
| 6. qtyFix = 0 | hasil valid, ditulis 0 |
| 7. Nama sama, kode beda | tidak dicocokkan otomatis, hanya saran |

Performa terukur: 25.000 SKU template × 30.000 baris SO diproses dalam beberapa detik di Web Worker, termasuk pembuatan file Excel.

---

## 9. Keamanan & privasi

- Tidak ada backend dan tidak ada pengiriman data. File dibaca dengan `FileReader` / `arrayBuffer()` di perangkat Anda.
- Riwayat dan file hasil hanya tersimpan di IndexedDB browser Anda, dan bisa dihapus dari menu Riwayat.
- Batas ukuran per file 200 MB. File kosong, rusak, terenkripsi, atau berformat salah ditolak sebelum diproses.

## Lisensi pihak ketiga
- JSZip © Stuart Knightley dkk. — MIT / GPLv3 (dual license), `vendor/jszip.min.js`.
- SheetJS Community Edition — Apache 2.0 (opsional, dimuat bila tersedia).
