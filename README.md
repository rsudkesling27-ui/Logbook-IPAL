# Aplikasi Logbook IPAL Rumah Sakit

Aplikasi web berbasis **Google Sheets + Google Apps Script** untuk mencatat operasional IPAL rumah sakit (sistem MLE-MBBR), memantau kualitas air, mencatat perawatan, serta mencetak logbook dan laporan bulanan. Tanpa server, cukup akun Google.

## Fitur
- Login username/password (peran **petugas** dan **admin**), kata sandi disimpan sebagai hash, ada batas percobaan login.
- Checklist inspeksi, data harian (debit dihitung otomatis dari selisih meteran), hasil uji kualitas air, catatan perawatan.
- Jam input otomatis (WITA), edit data, dan jejak perubahan (sheet `LogEdit`).
- Ringkasan dengan diagram, Logbook harian, Logbook checklist, Laporan bulanan, Analisa otomatis (tanpa biaya).
- Tanda tangan langsung di layar, cetak/PDF.
- Admin dapat mengelola parameter, butir checklist, parameter air (beserta baku mutu), unit dan jenis perawatan.
- Unggah SPO IPAL dengan format nama otomatis `KODE_Judul-Singkat_RevNN_YYYYMMDD.ext`, dan SPO penggunaan aplikasi di dalam aplikasi.

## Cara memasang
1. Buat Google Sheet baru, lalu buka **Extensions > Apps Script**.
2. Tempel isi `Code.gs` ke file kode, dan buat file HTML bernama `Index` berisi `Index.html`.
3. Buka **Project Settings > Script Properties**, tambahkan `PASSWORD_AWAL` (minimal 8 karakter). Password ini dipakai akun awal `admin` dan `petugas`, dan wajib diganti saat login pertama.
4. Jalankan fungsi `setupSheets` sekali, lalu `izinDrive` (untuk fitur unggah SPO) dan setujui izin.
5. **Deploy > New deployment > Web app**: *Execute as: Me*, *Who has access: Anyone*. Bagikan link yang berakhiran `/exec`.
6. Pembaruan berikutnya: **Deploy > Manage deployments > ikon pensil > Version: New version > Deploy** (link tetap sama).

## Keamanan
- Aplikasi memuat data operasional rumah sakit. Batasi akses Google Sheet dan jangan menyimpan data pasien di kolom catatan.
- Jangan mempublikasikan link `/exec`, ID Google Sheet, atau kredensial apa pun di repositori ini.
- Angka baku mutu bawaan hanya contoh. Sesuaikan dengan persetujuan lingkungan fasilitas Anda dan peraturan yang berlaku.

## Disclaimer
Alat bantu pencatatan, bukan pengganti penilaian penanggung jawab IPAL atau kewajiban pelaporan resmi.
