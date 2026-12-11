# koreksi-ljk-docx

Skill AI Coding Agent untuk **mengoreksi lembar kerja/jawaban siswa (LJK) hasil scan** secara detail per butir soal (SD Kelas 1–6 maupun jenjang SMP/SMA/Madrasah), lalu menyusun rekap nilai dan rincian koreksiannya ke dalam **dokumen Word (`.docx`) hitam putih ukuran kertas A4** yang hemat tinta dan siap cetak.

## Fitur Utama

1. **Pre-Flight Feedback & Klarifikasi Sebelum Proses**
   - Agen memeriksa isi folder kerja terlebih dahulu (jumlah halaman scan, kunci jawaban, naskah soal, file Excel).
   - Memberikan umpan balik tentang kelengkapan berkas dan mengajukan pertanyaan/opsi yang mungkin terlewat (jenjang/kelas, jumlah halaman per siswa, bobot skor & KKM, layout detail vs ringkas, analisis butir soal, daftar remedial, dan blok tanda tangan).
2. **Hemat Token**
   - Ekstraksi PDF menjadi JPEG *grayscale* 130 DPI (`scripts/split_ljk_pdf.py`) — jauh lebih ringan dibanding PNG penuh.
   - Pembuatan **montase header** (`headers_montage_*.jpg`) sehingga pemetaan seluruh nama & nomor ujian siswa cukup dibaca dalam 1–2 gambar.
   - Transkripsi langsung ke JSON terstruktur tanpa membaca ulang halaman yang sudah dikoreksi.
3. **Output DOCX Hitam Putih (A4) Siap Cetak**
   - Generator deterministik (`scripts/build_koreksi_docx_bw.py`) dengan palet monokrom tajam (`#000000`, `#333333`, `#F2F2F2`).
   - Fleksibel untuk berbagai kombinasi soal: Pilihan Ganda (PG), PG Kompleks (PGK), Isian Singkat, Menjodohkan, dan Uraian.
   - Mendukung mode **Detail** (1 halaman per siswa) maupun **Ringkas**, dilengkapi analisis daya serap butir soal, daftar tuntas/remedial, pembanding nilai Excel, dan blok tanda tangan.

## Struktur Paket

```text
koreksi-ljk-docx/
├── SKILL.md                          # Instruksi utama skill untuk agen
├── README.md                         # Dokumentasi repositori
├── LICENSE                           # Lisensi MIT
├── requirements.txt                  # Dependensi Python
├── .gitignore
└── scripts/
    ├── split_ljk_pdf.py              # Cek jumlah halaman & ekstrak PDF scan hemat token
    └── build_koreksi_docx_bw.py      # Generator laporan DOCX hitam putih kertas A4
```

## Prasyarat

Pastikan Python 3.9+ terpasang, lalu instal dependensi berikut:

```bash
pip install -r requirements.txt
```

Isi `requirements.txt`:
- `python-docx`
- `PyMuPDF`
- `Pillow`

## Cara Pemasangan Skill

### Antigravity / Gemini CLI
Salin folder repositori ini ke direktori skill lokal Anda:

- **Windows (PowerShell):**
  ```powershell
  git clone https://github.com/<USERNAME>/koreksi-ljk-docx.git "$env:USERPROFILE\.gemini\config\skills\koreksi-ljk-docx"
  ```
- **macOS / Linux:**
  ```bash
  git clone https://github.com/<USERNAME>/koreksi-ljk-docx.git ~/.gemini/config/skills/koreksi-ljk-docx
  ```

Atau pasang di level workspace dengan menyalinnya ke `.agents/skills/koreksi-ljk-docx/`.

## Penggunaan Skrip Secara Mandiri

1. **Cek jumlah halaman PDF scan (tanpa render):**
   ```bash
   python scripts/split_ljk_pdf.py --pdf "scan_ljk.pdf" --inspect
   ```
2. **Ekstrak halaman & buat montase header:**
   ```bash
   python scripts/split_ljk_pdf.py --pdf "scan_ljk.pdf" --pages-per-student 4 --out "scratch/kelas3"
   ```
3. **Buat DOCX Hitam Putih A4 dari JSON terverifikasi:**
   ```bash
   python scripts/build_koreksi_docx_bw.py --input "scratch/kelas3/koreksi_data.json" --output "Laporan_Koreksi_Hitam_Putih_A4.docx"
   ```

## Lisensi

Dirilis di bawah lisensi [MIT](LICENSE).
