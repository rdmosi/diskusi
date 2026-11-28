# Ruang Diskusi

Aplikasi diskusi via teks. Tanpa login, tanpa daftar: pengunjung cukup isi nama, langsung gabung. Bisa kirim teks, foto, video, dan dokumen. Bisa bikin banyak ruang diskusi per topik.

## Fitur

- Masuk hanya dengan nama (disimpan di browser, tidak perlu akun)
- Diskusi teks realtime (Socket.IO) + riwayat pesan tersimpan
- Banyak ruang diskusi, bisa buat ruang baru
- Upload foto (JPG, PNG, GIF, WebP), video (MP4, WebM, MOV), dan dokumen (PDF, Word, Excel, PowerPoint, TXT, CSV, ZIP) — maks 50 MB per file
- Jumlah orang online per ruang

## Cara jalanin di laptop sendiri

Butuh Node.js 18 ke atas.

```bash
npm install
npm start
```

Buka http://localhost:3000 di browser.

Pesan tersimpan di `data/db.json`, file upload tersimpan di `public/uploads`.

## Cara dapat link publik (biar bisa disebar ke mana saja)

Aplikasi ini butuh server yang jalan terus, jadi **tidak bisa** hanya di-host di
GitHub Pages (GitHub Pages hanya untuk halaman statis, tanpa server dan tanpa
penyimpanan pesan).

Cara termudah yang gratis:

1. Push repo ini ke GitHub (sudah disiapkan).
2. Daftar di [Render](https://render.com) (gratis) → New → Web Service →
   pilih repo ini.
3. Build Command: `npm install` — Start Command: `npm start` — pilih paket Free.
4. Render akan memberi URL publik, misal `https://ruang-diskusi.onrender.com`.
   Sebarkan URL itu ke mana saja: WhatsApp, Facebook, YouTube, TikTok.

Catatan: di paket gratis Render, file upload tersimpan di server dan bisa hilang
kalau server di-restart/dibangun ulang, dan server gratis "tidur" kalau lama
tidak dibuka (bangun lagi sekitar 30–60 detik saat pertama dibuka). Pesan teks
juga tersimpan di file `data/db.json` di server yang sama.

## Struktur

```
server.js            Server Express + Socket.IO + upload
public/index.html    Halaman utama
public/app.js        Logika chat di browser
public/style.css     Tampilan
data/db.json         Pesan + ruang (dibuat otomatis saat pertama jalan)
public/uploads/      File yang diunggah (dibuat otomatis)
render.yaml          Konfigurasi deploy ke Render
```
