# Reconcile Stock Pro V11 Secure Mobile

## Perubahan utama
- **Template XLSX wajib** untuk menjaga struktur, sheet, formula, style, merge, dan format tetap utuh.
- Upload hanya menyimpan objek file di memori browser; template **tidak pernah ditulis saat upload**.
- Engine membaca template sebagai sumber dan membuat **salinan XLSX**. Hanya sel pada kolom **HASIL SO** untuk SKU yang cocok yang diisi.
- Odoo → SAP → Kode Item tetap menjadi prioritas pencocokan.
- Qty dari beberapa file SO untuk SKU yang sama dijumlahkan.
- Tidak ada perubahan pada kolom Kode SAP/Odoo/Kode Item/Nama/Target.
- Jika kolom `HASIL SO` tidak ditemukan pada baris header yang sama dengan kode produk, sheet dilewati sehingga aplikasi tidak menulis ke kolom yang salah.
- Proses XLSX berat tetap berjalan di Web Worker agar UI Android tidak freeze.
- Batas keamanan/stabilitas: template 30 MB, setiap SO 20 MB, total SO 100 MB, maksimal 80 file.
- CSP ditambahkan dan objek/eval/frame injection dibatasi.
- File SO yang tidak ditemukan tetap dapat diekspor terpisah.

## Catatan keamanan
Aplikasi ini adalah web client-side. Tidak ada sistem web yang dapat dijamin 100% tidak bisa dibobol. Versi ini sengaja tidak menyimpan kredensial/API key/server secret dan memproses data di perangkat. Untuk deployment produksi, gunakan HTTPS, aktifkan proteksi branch/repository, dan jika memakai server/API tambahkan autentikasi serta rate limiting di sisi server.

## Dependensi
- SheetJS CE 0.18.5
- JSZip 3.10.1
Keduanya dimuat dari jsDelivr pada runtime.
