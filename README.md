# Travel Shuttle (Google Apps Script)

Website tiket travel antar kota: landing page, cari jadwal, pilih kursi di denah armada, e-tiket boarding pass, cek tiket, dan panel operator (manifest, check-in, laporan). Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (rute, jadwal, denah, booking, manifest, laporan)
- `Index.html`: landing page + pencarian + pilih kursi + e-tiket + cek tiket
- `Admin.html`: panel operator (`?page=admin`)
- `Css.html`: gaya boarding pass, ikon, penggambar denah kursi
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Admin`, `Css` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh` untuk melihat rute, jadwal, armada, dan booking contoh.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Sheet
- **Pengaturan**: nama travel, tagline, `wa_admin`, `rekening`, `tutup_menit`, `batas_bayar_menit`, `maks_hari`, `maks_kursi`, `password_admin` (wajib diganti).
- **Armada**: Kode, Nama, Layout, Plat, Fasilitas.
- **Rute**: Kode, Asal, Tujuan, Durasi Menit, Harga, Aktif.
- **Jadwal**: Kode, Rute, Jam (`HH:mm`), Armada, Hari (`1` = Senin ... `7` = Minggu, pisah koma), Aktif.
- **Titik Jemput**: Kota (sama dengan nama kota di Rute), Nama Titik, Alamat.
- **Booking**: terisi otomatis. Status: Menunggu, Lunas, Batal.

## Menulis layout armada
Setiap baris kursi dipisah `|`, setiap sel dipisah `,`. `S` = sopir, `_` = lorong/kosong, angka = nomor kursi. Contoh Hiace 14 kursi:

```
S,_,1|2,_,3|4,5,6|7,8,9|10,11,12|13,14,_
```

Baris pertama adalah bagian depan mobil.

## Catatan keamanan
- Pengecekan kursi dan penulisan booking memakai LockService, satu kursi tidak bisa terjual dua kali.
- Booking belum bayar otomatis melepas kursi setelah `batas_bayar_menit`.
- Denah publik tidak menampilkan nama atau nomor penumpang.
- Cek tiket wajib kode booking + 4 digit HP dan dibatasi percobaannya.
- Mengganti password admin di sheet langsung membatalkan sesi lama.
- Ekspor CSV memberi tanda `'` pada sel yang diawali `= + - @`.
