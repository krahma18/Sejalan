# Sejalan

Aplikasi web untuk menemukan dan menilai tempat yang ramah kursi roda. Front end statis (GitHub Pages), backend Google Sheets lewat Google Apps Script.

```
index.html          aplikasi (satu file)
config.js           isi API_URL di sini
apps-script/Code.gs backend, ditempel ke Apps Script
```

Kalau `API_URL` di `config.js` kosong, aplikasi berjalan dalam mode demo: data hanya di browser, tidak ke Google Sheets.

## 1. Pasang backend (Google Sheets + Apps Script)

1. Buat Google Sheets baru (kosong), beri nama misalnya `Sejalan DB`.
2. Menu **Extensions > Apps Script**. Hapus isi editor, tempel seluruh isi `apps-script/Code.gs`, simpan.
3. Pilih fungsi **setup** di dropdown, klik **Run**, izinkan akses. Ini membuat sheet `Places`, `Questions`, `Votes`, `Reviews`, `Users`, `Config` dan mengisi data awal (68 tempat dan 8 pertanyaan).
4. Buka sheet **Config**, salin nilai `inviteCode`. Kode inilah yang dipakai untuk mendaftar sebagai admin. Jangan dibagikan sembarangan.
5. **Deploy > New deployment > Web app**:
   - Execute as: **Me**
   - Who has access: **Anyone**
6. Salin URL web app (berakhiran `/exec`).

Setiap kali `Code.gs` diubah, buat deployment baru atau pilih **Manage deployments > Edit > New version**, kalau tidak URL lama masih memakai kode lama.

Data suara contoh (skor bawaan prototipe) ikut terisi di sheet `Votes`. Untuk memakai data nyata saja, jalankan fungsi **clearDemoVotes** sekali.

## 2. Hubungkan front end

Edit `config.js`:

```js
window.SEJALAN_CONFIG = {
  API_URL: 'https://script.google.com/macros/s/XXXXXXXX/exec'
};
```

## 3. Publikasikan di GitHub Pages

1. Buat repository baru di GitHub (publik), misalnya `sejalan`.
2. Upload `index.html`, `config.js`, `README.md`, dan folder `apps-script`.
3. **Settings > Pages > Build and deployment**: Source **Deploy from a branch**, Branch **main**, folder **/ (root)**, Save.
4. Tunggu 1 sampai 2 menit. Alamatnya `https://<username>.github.io/sejalan/`.

Lewat terminal:

```bash
git init -b main
git add .
git commit -m "Sejalan: front end dan backend Google Sheets"
git remote add origin https://github.com/<username>/sejalan.git
git push -u origin main
```

## Cara kerja data

| Sheet | Isi |
|---|---|
| Places | master tempat, termasuk tempat tambahan pengguna (`isNew`, `status` pending atau verified) |
| Questions | pertanyaan aksesibilitas, bobot, status aktif (diedit dari panel admin) |
| Votes | jumlah jawaban Ya, Sebagian, Tidak per tempat per pertanyaan |
| Reviews | ulasan: rating, teks, jawaban |
| Users | akun, peran, poin, hash kata sandi, token sesi |
| Config | `inviteCode` admin |

Aturan skor tidak berubah dari prototipe: Ya = 1, Sebagian = 0,5, Tidak = 0, tertimbang bobot pertanyaan.

## Catatan keamanan dan batasan

- Sheet berisi email dan hash kata sandi. **Jangan bagikan Google Sheets-nya** ke orang lain, dan jangan menaruh data pribadi sensitif di dalamnya.
- Kata sandi disimpan sebagai hash bergaram (SHA-256 diulang). Ini cukup untuk proyek komunitas kecil, tetapi bukan pengganti layanan autentikasi khusus. Tidak ada fitur lupa kata sandi; admin dapat menghapus baris pengguna di sheet `Users` agar orang tersebut bisa mendaftar ulang.
- Login dibatasi 8 percobaan gagal per email per 15 menit. Sesi berlaku 30 hari.
- Satu pengguna hanya bisa mengulas satu tempat sekali per 24 jam.
- Kolom jarak (`km`) di sheet `Places` masih angka contoh, sehingga urutan "Terdekat" belum memakai lokasi pengguna.
- Apps Script punya kuota harian dan tiap permintaan butuh sekitar 1 detik. Cukup untuk ratusan pengguna per hari, tidak untuk lalu lintas besar.
- Sesi disimpan di `localStorage` browser dengan token acak.
