# Aturan data UAT Script (wajib)

- **Jangan pernah merevisi isi data dari UAT Script** (value header, isi Request/Response Body, Remarks, status). Semua isi dokumen mengikuti UAT Script yang di-upload.
- Bila ada yang tidak sesuai (JSON tidak valid, kutip miring “ ”, header value kosong, kutip tidak berpasangan, status/Remarks janggal, dll.) **cukup beri notifikasi** per kasus, dengan nomor kasus sesuai penomoran Lampiran 7C. Perbaikan dilakukan user di UAT Script.
- Format Lampiran 7C:
  - Header Request: beautify, satu header per baris `"Key=Value"` di dalam `[ ]`.
  - Request Body: beautify (indentasi 2 spasi), termasuk JSON tidak valid — hanya enter/indentasi di luar tanda kutip yang diatur.
  - Response Body: satu baris.
  - Urutan section FT/VA: Balance Inquiry, Intrabank, Interbank, RTGS, SKNBI, Virtual Account. **Interbank Transfer via BI FAST, VA Prima & VA BI FAST TIDAK dicantumkan di 7C** (keputusan final user).
  - API yang tidak digunakan (semua case tidak dites/N/A) tidak ditampilkan (blok info + tabel); **nomor section berikutnya ikut bergeser** (mis. Intrabank tidak digunakan → Interbank 2.x, RTGS 3.x). QRIS memakai nomor asli.
  - Bila semua API tidak digunakan, Lampiran 7C tidak dibuat sama sekali.
- Perubahan perilaku terhadap data harus dikonfirmasi user terlebih dahulu.
- Nama field / value yang "aneh" di Request Body (mis. `accountNo1`, field kosong, format salah) bisa **sengaja dibuat untuk skenario negatif** — jangan dianggap salah ketik dan jangan diberi notifikasi/saran perbaikan; yang dinotifikasi hanya masalah struktur (JSON tidak valid, label tidak dikenali, dll.).
- **Satu-satunya revisi yang disetujui user:** JSON (Request/Response Body) yang tidak valid HANYA karena tanda kutip miring “ ” → diganti kutip biasa `"`. Revisi hanya dipakai bila hasilnya JSON valid; setiap revisi WAJIB diberi notifikasi berawalan `DIREVISI` (ditampilkan terpisah di aplikasi). Kutip miring di dalam isi JSON yang sudah valid tidak disentuh.
