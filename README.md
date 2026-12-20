# DokuKonverter

Aplikasi Windows untuk **konversi, kompres, dan mengolah dokumen** sehari-hari di kantor. Semua proses berjalan di komputer sendiri, **tanpa internet**, dan file tidak diunggah ke mana pun.

![Beranda](docs/screenshot/7-desain-baru-beranda.png)

## Unduh & pasang

1. Unduh **DokuKonverter-Setup-1.0.0.exe** dari halaman [Releases](../../releases). Installer dibuat otomatis oleh GitHub Actions setiap ada tag versi baru (misalnya `v1.0.1`).
2. Jalankan installer (tidak perlu hak admin). Jika muncul *"Windows protected your PC"*, klik **More info → Run anyway**.
3. Buka **DokuKonverter** dari Desktop atau Start Menu. Aplikasi terbuka di jendelanya sendiri dan berhenti saat jendela ditutup.

Installer sudah berisi Python, semua komponen, dan model AI, jadi tidak perlu memasang apa pun lagi.

## Fitur

| Kategori | Alat |
|---|---|
| **Konversi** | PDF ke Word · Word/Excel/PowerPoint ke PDF · PDF ke Excel (tabel) · PDF ke PowerPoint · PDF ke Gambar · Gambar ke PDF · PDF ke Teks |
| **Atur PDF** | Gabung · Pisah · Ambil/Hapus halaman · Putar · Nomor halaman · Watermark · Kunci & buka password |
| **Kantor & Admin** | Tanda tangan & stempel (geser di pratinjau) · Surat massal (Word + Excel) · Foto dokumen jadi scan · Scan ke teks (OCR) · Pembuat QR code |
| **Foto & Gambar** | Hapus/ganti background + pas foto 2x3, 3x4, 4x6 · Ubah ukuran · Ubah format |
| **Kompres** | PDF · Word/Excel/PowerPoint · Gambar (3 tingkat) |

Catatan:
- Word/Excel/PowerPoint ke PDF dan hasil PDF di Surat Massal memakai Microsoft Office atau LibreOffice yang terpasang.
- OCR paling akurat untuk teks cetak yang jelas.

| | |
|---|---|
| ![Tanda tangan](docs/screenshot/11-tanda-tangan.png) | ![Hapus background](docs/screenshot/8-desain-baru-hapus-bg.png) |
| ![Surat massal](docs/screenshot/12-surat-massal.png) | ![Kompres](docs/screenshot/9-desain-baru-kompres.png) |

## Menjalankan dari kode sumber

Butuh Python 3.10–3.13.

- **Windows:** klik dua kali `Jalankan.bat` (otomatis membuat `.venv` dan memasang paket).
- **Manual:**
  ```bash
  python -m venv .venv
  .venv/Scripts/pip install -r requirements.txt   # Linux/macOS: .venv/bin/pip
  .venv/Scripts/python app.py
  ```
  Lalu buka http://127.0.0.1:5050. Model hapus background (~170 MB) diunduh otomatis saat pertama dipakai.

## Membuat installer

Installer dibuat dari Linux (tidak perlu Windows):

```bash
sudo apt-get install -y mingw-w64 nsis unzip curl
./build/build-installer.sh      # hasil: dist/DokuKonverter-Setup-1.0.0.exe
```

Skrip ini mengambil Python Windows resmi (NuGet), wheel Windows dari PyPI, runtime Visual C++, dan model AI, lalu membungkusnya dengan peluncur `DokuKonverter.exe` dan installer NSIS.

## Struktur

```
app.py               server lokal (Flask/Waitress) + mode jendela desktop
converters.py        semua fungsi konversi & pengolahan
templates/index.html tampilan aplikasi
build/               peluncur .exe, skrip NSIS, dan skrip build installer
```
