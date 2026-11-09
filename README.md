# Turnamen & Bagan Pertandingan (Google Apps Script)

Aplikasi pendaftaran tim dan bagan sistem gugur untuk lomba futsal, e-sports, bulutangkis, atau classmeeting. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (pendaftaran, verifikasi, undi bagan, skor, laporan)
- `Index.html`: halaman publik (bagan, jadwal & hasil, daftar tim, cek status)
- `Admin.html`: panel panitia (`?page=admin`)
- `Css.html`: gaya, ikon, dan fungsi bersama (termasuk penggambar bagan)
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat 3 kategori, 29 tim, dan 2 bagan contoh.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama acara, penyelenggara, lokasi, tanggal, rekening, WA panitia, maksimal anggota, `password_admin` (wajib diganti).
- **Kategori**: Kode, Nama Kategori, Slot Maksimal (2-64), Biaya, Keterangan, Status (`Buka` / `Tutup`; `Berjalan` dan `Selesai` diisi otomatis).
- **Tim**: terisi dari form. Status: Menunggu, Terverifikasi, Ditolak. Kolom Seed boleh diisi dari panel.
- **Pertandingan**: dibuat otomatis saat bagan diundi. Jangan diedit manual saat turnamen berjalan.

## Alur panitia
1. Buka pendaftaran kategori, tunggu tim mendaftar dan mengirim bukti transfer.
2. Verifikasi tim yang sudah membayar, isi seed unggulan bila perlu (1 = teratas).
3. Tekan **Undi & buat bagan**. Pendaftaran kategori otomatis tertutup.
4. Klik pertandingan untuk mengisi jadwal, lokasi, dan skor. Pemenang otomatis maju.
5. Bagan bisa direset selama belum ada laga yang dimainkan.

## Catatan keamanan
- Slot, nama tim, dan nomor WA dicek di server dengan LockService.
- Nomor WA dan nama kapten tidak pernah dikirim ke halaman publik.
- Kode akses tim disimpan sebagai hash HMAC, bukan teks asli.
- Mengganti password admin di sheet langsung membatalkan sesi lama.
- Ekspor CSV memberi tanda `'` pada sel yang diawali `= + - @`.
