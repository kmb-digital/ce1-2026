# Panduan Pasang — Analisa Penilaian Pensyarah KMB

Sistem ini ada 2 bahagian:
- **Code.gs**: backend Apps Script. Data disimpan dalam Google Sheet dan fail Excel dalam Google Drive.
- **index.html**: muka depan untuk guru, KJ dan admin.

Log masuk sebagai **admin@kmb-digital-unit.net** sebelum mula.

## 1. Sediakan Google Sheet + Apps Script
1. Di Google Drive, cipta Google Sheet baharu bernama `ANALISA PENILAIAN PENSYARAH - DATA`.
2. Buka **Extensions → Apps Script**.
3. Padam kod asal dalam `Code.gs`, kemudian tampal isi fail **apps-script/Code.gs** dari repo ini.
4. Klik **+ → HTML**, namakan fail `index` (tanpa .html), kemudian tampal isi fail **apps-script/index.html**. Ini ialah salinan sandaran, supaya URL /exec juga boleh dibuka terus.
5. Pilih fungsi `setup` di bar atas dan tekan **Run**. Benarkan akses bila diminta.
   Langkah ini mencipta tab STAF, PENILAIAN, TETAPAN, LOG, serta folder Drive *Analisa Penilaian Pensyarah - Fail Excel*.

## 2. Daftar diri sebagai admin
Buka tab **STAF** dalam Sheet dan isi satu baris:

| emel | nama | jabatan | no_gaji | peranan | aktif | mesti_tukar |
|---|---|---|---|---|---|---|
| emel MARA anda | SURYANI BINTI SULONG | SAINS SOSIAL | nombor gaji anda | ADMIN | YA | YA |

Kolum lain boleh dibiarkan kosong. Staf lain lebih mudah ditambah dari halaman Admin dalam sistem (langkah 5).

## 3. Deploy sebagai Web App
1. Klik **Deploy → New deployment → Web app**.
2. Pilih **Execute as: Me** dan **Who has access: Anyone**.
3. Tekan **Deploy**, kemudian salin **Web app URL** (berakhir dengan `/exec`).

## 4. Sambungkan laman GitHub
1. Di repo `kmb-digital/ce1-2026`, buka fail **config.js** dan klik ✏️.
2. Gantikan `PASTE_WEB_APP_URL_HERE` dengan URL `/exec` tadi, kemudian Commit.
3. Pergi ke **Settings → Pages**, pilih *Deploy from a branch → main → / (root)*, kemudian Save.
4. Laman akan tersedia di **https://kmb-digital.github.io/ce1-2026/**. Kongsi pautan ini dengan guru.
   Guru juga boleh "Add to Home Screen" di telefon, dan sistem akan dibuka seperti aplikasi.

## 5. Mula guna (sebagai admin)
1. Log masuk. Kata laluan kali pertama ialah nombor gaji, dan sistem akan minta anda menukarnya.
2. Pergi ke tab **Admin → Import Excel** dan muat naik Excel MS Forms. Sesi dan CE dikesan secara automatik dari nama fail.
3. Tekan **Tambah nama dari data penilaian**. Semua pensyarah dalam Excel akan masuk ke senarai staf.
4. Isi **emel MARA** dan **no. gaji** setiap guru. Tetapkan peranan **KJ** untuk Ketua Jabatan, isi subjek, kemudian tekan **Simpan senarai staf**.
5. Di **Tetapan borang**, pastikan sesi dan CE betul, dan tandakan *Borang dibuka* jika guru akan mengisi penilaian dalam sistem.

## Peranan
| Peranan | Boleh lihat | Boleh buat |
|---|---|---|
| GURU | Laporan sendiri | Isi borang penilaian, padam penilaian sendiri semasa borang dibuka |
| KU | Semua laporan pensyarah dalam unitnya (kolum Unit dalam STAF) | Sama seperti guru, ditambah Status Penilaian dan laporan unit |
| KJ | Semua laporan dalam jabatannya | Sama seperti guru, ditambah Status Penilaian, PDF dan Excel jabatan |
| ADMIN | Semua | Import Excel, urus staf, reset kata laluan, buka/tutup borang, padam rekod |

## Bila ada Excel baharu dari MS Forms
Pergi ke **Admin → Import Excel** dan muat naik fail terkini. Rekod import lama bagi sesi + CE yang sama akan diganti. Penilaian yang diisi terus dalam sistem tidak terjejas.

## Kemas kini kod pada masa depan
Selepas menukar Code.gs atau index, pergi ke **Deploy → Manage deployments → ✏️ → Version: New version → Deploy**. URL tidak berubah.

## Nota keselamatan
- Kata laluan disimpan sebagai hash. Nombor gaji hanya digunakan untuk log masuk kali pertama atau selepas reset.
- Selepas 5 cubaan salah, akaun dikunci selama 10 minit.
- Jangan kongsi Google Sheet data dengan guru lain. Semua akses melalui sistem.

## Sambung ke akaun Sistem Peperiksaan KMB (log masuk dikongsi)
Dengan sambungan ini, guru log masuk dengan **emel dan kata laluan Sistem Peperiksaan**: satu akaun untuk kedua-dua sistem. Peranan **KETUA_JABATAN → KJ** dan **KETUA_UNIT → KU** diambil terus dari tab PENGGUNA. Nombor gaji tidak diperlukan.

1. **ID Sheet exam:** dalam `Code.gs`, isi `const EXAM_SHEET_ID = '...';` dengan ID Google Sheet sistem exam (bahagian antara `/d/` dan `/edit` dalam URL).
2. **PEPPER:** buka projek Apps Script **Portal Staf** sistem exam → ⚙️ Project Settings → Script Properties, kemudian salin nilai `PEPPER`. Dalam projek Apps Script **CE**, buka ⚙️ Project Settings → Script Properties → Add property: `EXAM_PEPPER` = nilai tadi.
3. **Admin CE:** dalam tab **TETAPAN** Sheet CE, isi `admin_emel` = emel MARA anda. Untuk lebih daripada seorang admin, pisahkan emel dengan `;`. Peranan SUPERADMIN (UPP) dalam sistem exam **tidak** menjadi admin CE.
4. Jalankan `setup()` sekali lagi, kemudian **Deploy → Manage deployments → New version**.
5. Log masuk sebagai admin → **Pentadbiran → Senarai staf → Tarik staf dari Sistem Peperiksaan**. Sistem akan memadankan emel dengan nama sedia ada (ejaan berbeza disimpan dalam "Nama lain"). Lengkapkan **Jabatan**, **Unit** dan **Subjek**, kemudian **Simpan**.

Nota:
- Tukar kata laluan dalam sistem CE akan menukar kata laluan Sistem Peperiksaan juga, kerana akaunnya sama.
- Set semula kata laluan dibuat oleh UPPD dalam Sistem Peperiksaan.
- Kata laluan awal yang lebih 14 hari dan belum ditukar akan ditolak, sama seperti dalam sistem exam.

## Super Admin, Admin dan Permohonan Edit
- **Super Admin**: semua kuasa, iaitu tetapan, import Excel, senarai staf, padam rekod, dan meluluskan atau menolak permohonan edit. Tetapkan dalam tab **TETAPAN** → `superadmin_emel` (emel anda), atau peranan `SUPERADMIN` dalam tab STAF.
- **Admin**: boleh melihat semua laporan, status dan analisa, tetapi **tidak boleh** mengubah apa-apa. Tetapkan dalam `admin_emel`, atau peranan `ADMIN` dalam STAF.
- Jika `superadmin_emel` kosong dan tiada staf berperanan SUPERADMIN, Admin bertindak sebagai Super Admin, sama seperti versi lama.
- **Permohonan edit**: penilai tidak lagi boleh memadam penilaian sendiri. Dalam *Penilaian Saya Buat*, penilai tekan **Mohon edit** dan nyatakan sebab. Super Admin menerima emel dan notis dalam menu **Permohonan Edit**, kemudian meluluskan atau menolak. Bila diluluskan, penilai tekan **Edit sekarang** dan boleh menyimpan perubahan sekali sahaja. Permohonan direkod dalam tab **PERMOHONAN**.
- Emel dihantar melalui Gmail akaun pemilik skrip. Kali pertama, Apps Script akan meminta kebenaran Gmail: jalankan `setup()` dan benarkan. Emel mungkin masuk ke folder Junk dalam Outlook MARA.

## Data ikut tahun (arkib)
- Tahun setiap penilaian diambil daripada sesinya (cth. `JUN-DIS 2026` → 2026). Data lama tidak dipindah.
- Hanya **tahun semasa** (tahun sesi aktif dalam Tetapan) boleh diisi, diedit, diimport atau dipadam. Tahun lain ialah **arkib, baca sahaja**: semakan ini dibuat di server, bukan di skrin sahaja.
- Semua pengguna boleh tukar tahun di bahagian atas (cth. `2027 · semasa` / `2026 · arkib`) untuk melihat dan memuat turun laporan tahun lepas, ikut peranan masing-masing.
- **Mula tahun baharu** (Super Admin): Pentadbiran → Tahun penilaian → *Mula tahun baharu*. Isi sesi pertama (cth. `JUN-DIS 2027`) dan taip tahun untuk sahkan. Sistem akan:
  1. simpan salinan penuh Google Sheet ke folder Drive sistem (sandaran);
  2. simpan salinan senarai staf tahun lama dalam tab `STAF_ARKIB` (tanpa nombor gaji/kata laluan);
  3. tutup permohonan edit yang belum selesai;
  4. tukar sesi aktif ke tahun baharu dan buka borang.
- Sesi aktif dalam *Tetapan borang* hanya boleh ditukar dalam tahun yang sama. Untuk tukar tahun, mesti guna *Mula tahun baharu*.
