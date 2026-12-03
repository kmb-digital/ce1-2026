# Penilaian Pensyarah CE · Kolej MARA Banting

Sistem dalam talian untuk borang penilaian pensyarah (CE) beserta analisa individu dan analisa jabatan.
Dibangunkan oleh **Unit Digitalisasi KMB**.

🔗 **https://kmb-digital.github.io/ce1-2027/**

## Fungsi
- **Guru:** isi borang penilaian (30 kriteria + ulasan), lihat dan muat turun laporan sendiri dalam PDF.
- **Ketua Jabatan:** ringkasan, laporan jabatan (PDF/Excel) dan laporan individu bagi jabatannya.
- **Admin:** import Excel MS Forms, urus staf dan akaun, buka/tutup borang, akses semua jabatan.
- Log masuk dengan emel MARA. Kata laluan pertama ialah nombor gaji, dan pengguna wajib menukarnya.

## Struktur
| Fail | Fungsi |
|---|---|
| `index.html` | Aplikasi (GitHub Pages) |
| `config.js` | URL Web App Apps Script |
| `apps-script/Code.gs` | Backend (Google Sheet + Drive) |
| `apps-script/index.html` | Salinan untuk projek Apps Script |
| `manifest.webmanifest`, ikon, `thumb.jpg` | PWA dan pratonton pautan |

Lihat **[PANDUAN.md](PANDUAN.md)** untuk langkah pemasangan.
