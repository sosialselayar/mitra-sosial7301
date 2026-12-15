# Dashboard Mitra BPS Selayar

Spreadsheet Google tetap menjadi database. Apps Script menjadi API, dan dashboard (`index.html`) bisa dibuka dari GitHub Pages atau langsung dari Apps Script.

```
index.html               dashboard (satu file, untuk GitHub Pages)
apps-script/Code.gs      server: dashboard + API JSON
apps-script/MitraClient.gs   tempel di aplikasi Apps Script lain untuk membaca data
apps-script/appsscript.json  manifest (opsional, untuk clasp)
```

Spreadsheet harus punya sheet `Data` (kolom `Nama Lengkap`) dan `Status P3K`. Sheet `Penugasan Survei`, `Daftar Survei`, `Daftar Label`, `Label Mitra`, dan `Catatan Mitra` dibuat otomatis.

## 1. Pasang Apps Script

1. Buka spreadsheet, **Extensions > Apps Script**.
2. Tempel isi `apps-script/Code.gs` ke `Code.gs`.
3. **Deploy > New deployment > Web app**, isi *Execute as*: **Me**, *Who has access*: **Anyone**.
4. Salin URL berakhiran `/exec`.

Setelah mengubah kode, perbarui lewat **Deploy > Manage deployments > ikon pensil > Version: New version**. URL tidak berubah.

Opsional: tambahkan file HTML bernama `Index` berisi `index.html`. Dashboard lalu juga bisa dibuka langsung dari URL `/exec`.

## 2. Pasang dashboard di GitHub Pages

1. Buat repo baru, unggah `index.html` (dan folder `apps-script` bila ingin menyimpan kodenya).
2. **Settings > Pages > Deploy from a branch**, pilih `main` dan `/ (root)`.
3. Buka `https://USER.github.io/REPO/?api=URL_EXEC_DARI_LANGKAH_1`. URL tersimpan di browser, jadi pembukaan berikutnya cukup tanpa `?api=`.

Dengan cara ini URL Apps Script tidak ikut tersimpan di repo. Bila lebih suka tetap, isi konstanta `API_URL` di bagian atas skrip `index.html`.

## 3. Pakai data dari aplikasi Apps Script lain

Tempel `apps-script/MitraClient.gs` ke project tujuan, isi `MITRA_API_URL`, lalu:

```js
const lulus = MitraDB.mitra({ status: 'Lulus PPPK' });
const satu  = MitraDB.byKey('730125050001');
const label = MitraDB.label();
```

Tiap mitra berbentuk `{ key, nama, status_p3k, whatsapp, survei: [], label: [], catatan, data: { ...semua kolom sheet } }`.
`key` adalah SOBAT ID (atau nama huruf kecil bila SOBAT ID kosong), sama dengan kunci di sheet pendukung.

Tanpa library, langsung lewat URL:

| URL | Isi |
|---|---|
| `?action=ping` | cek koneksi dan daftar aksi |
| `?action=mitra` | semua mitra; opsional `&status=`, `&key=`, `&sheet=` |
| `?action=survei` | daftar survei dan penugasannya |
| `?action=label` | daftar label dan penempelannya |
| `?action=catatan` | catatan per mitra |

Daftar ini juga tampil di tab **Pengaturan** dashboard.

## Keamanan

Web app dipasang dengan akses *Anyone* dan tanpa token. Siapa pun yang tahu URL `/exec` dapat membaca data mitra (termasuk telepon, email, alamat) dan mengubah label, catatan, serta penugasan survei lewat POST. Jangan menaruh URL itu di repo publik. Bila nanti perlu dibatasi, tambahkan pemeriksaan token di `doGet` dan `doPost`.
