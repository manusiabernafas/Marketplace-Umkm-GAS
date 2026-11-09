# Lapakita: Marketplace Multi-Toko dengan Checkout ke WhatsApp (Google Apps Script)

Marketplace untuk pasar online desa, komunitas UMKM, kampus, perumahan, atau bazar. Pembeli belanja dari banyak lapak, keranjang dipisah per penjual, lalu pesanan lengkap dengan kode dikirim ke WhatsApp penjual masing-masing. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (katalog, checkout, stok, token, panel penjual & pengelola, data contoh)
- `Index.html`: halaman pasar, halaman lapak, keranjang, cek pesanan, daftar lapak
- `Penjual.html`: panel penjual (`?page=penjual`)
- `Admin.html`: panel pengelola pasar (`?page=admin`)
- `Css.html`, `Js.html`: gaya dan fungsi bersama (ikon, format rupiah, ubin produk)
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Penjual`, `Admin`, `Css`, `Js` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh`: 11 lapak (2 menunggu persetujuan), 39 produk, sekitar 150 pesanan. PIN lapak contoh `246810`.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Alamat
| Halaman | URL |
|---|---|
| Pasar | `<url web app>` |
| Satu lapak | `<url web app>?toko=dapur-mbok-sri` |
| Cek pesanan langsung | `<url web app>?cek=LK-XXXXX` |
| Panel penjual | `<url web app>?page=penjual` |
| Panel pengelola | `<url web app>?page=admin` |

## Pengaturan (sheet Pengaturan)
`nama_pasar`, `tagline`, `wilayah`, `wa_admin`, `maks_produk_toko`, `setujui_otomatis` (YA/TIDAK), `password_admin` (wajib diganti).

Sheet **Kategori**: kode, nama, ikon (makanan, minuman, kue, fashion, kerajinan, kecantikan, tanaman, rumah, gadget, anak, jasa, lainnya), warna hex ubin, urutan.

## Foto produk
Kolom Gambar menerima link `https://` atau link berbagi Google Drive (file harus "Siapa saja yang memiliki link"). Tanpa foto, produk tampil sebagai ubin warna kategori berisi nama produk.

## Catatan keamanan
- Nomor WhatsApp penjual, hash PIN, dan data pembeli tidak pernah dikirim ke halaman publik.
- Harga dan stok selalu dihitung ulang di server; checkout dibungkus LockService.
- PIN disimpan sebagai HMAC. Token sesi ikut ditandatangani hash PIN/password, sehingga ganti PIN atau password langsung membatalkan sesi lama.
- Batas percobaan masuk dan batas pesanan per nomor via CacheService, honeypot di form publik, CSV aman dari formula injection.
- Jangan bagikan link spreadsheet ke penjual; mereka cukup memakai panel penjual.
