---
name: koreksi-ljk-docx
description: Koreksi detail lembar jawaban/kerja siswa (LJK) hasil scan untuk SD Kelas 1–6 maupun jenjang lainnya (SMP/SMA/Madrasah), lalu menyusun rekap dan rincian per butir soal ke dalam dokumen DOCX hitam putih kertas A4 yang hemat tinta dan siap cetak. Gunakan skill ini setiap kali pengguna meminta mengoreksi file scan LJK siswa, membuat rekap hasil koreksi ke DOCX, atau menyebut koreksi lembar kerja/ujian siswa per kelas.
---

# Koreksi Detail LJK Siswa ke DOCX Hitam Putih (A4)

Skill ini dirancang untuk mengoreksi hasil pindai (scan) lembar kerja/jawaban siswa secara akurat per butir soal, **hemat token**, dan menghasilkan laporan **DOCX hitam putih (monokrom) ukuran kertas A4** yang rapi dan siap cetak.

## Aturan Wajib Sebelum Memproses (Pre-Flight & Feedback)

**JANGAN langsung mengoreksi seluruh halaman LJK sebelum mendapat konfirmasi pengguna.**
Setiap kali skill ini dipanggil untuk berkas/kelas baru, lakukan langkah berikut terlebih dahulu:

1. **Inspeksi Cepat Workspace (Hemat Token):**
   - Daftar berkas di folder kerja (`Get-ChildItem` / `ls`) untuk menemukan file scan PDF/gambar, file kunci jawaban, naskah soal, atau file Excel rekap nilai.
   - Jika ada PDF scan LJK, cek jumlah halaman menggunakan Python (`pymupdf`) **tanpa** merender seluruh halaman ke gambar dulu.
2. **Berikan Feedback Singkat ke Pengguna:**
   - Laporkan temuan nyata: nama file scan & jumlah halamannya, apakah kunci jawaban/naskah soal sudah ditemukan, dan apakah ada file Excel pembanding/tujuan.
   - Soroti hal yang berpotensi terlewat atau belum jelas (misalnya: jumlah halaman per siswa, ada tidaknya rubrik uraian, selisih jumlah halaman yang tidak habis dibagi, atau belum adanya KKM).
3. **Ajukan Pertanyaan Balik & Opsi (gunakan `ask_question` bila cocok):**
   Berikan opsi yang mungkin terlupa oleh pengguna, mencakup:
   - **Identitas & Jenjang:** Kelas/Jenjang (Kelas 1–6 SD, SMP, SMA, atau lainnya) & Mata Pelajaran.
   - **Struktur Soal & Penilaian:** Jumlah halaman per siswa, tipe soal yang ada (PG, PGK, Isian, Menjodohkan, Uraian), aturan skor PGK (parsial vs mutlak), dan nilai KKM acuan (mis. 70 atau 75).
   - **Gaya Laporan DOCX Hitam Putih A4:**
     - *Rincian Penuh (1 halaman per siswa)* vs *Ringkas (hanya rekap + daftar salah)*.
     - *Opsi Tambahan yang Sering Terlewat:* Analisis daya serap butir soal, daftar siswa remedial/pengayaan, kolom catatan/selisih Excel, serta blok tanda tangan guru & kepala sekolah.
   - **Tindak Lanjut Excel:** Apakah hasil koreksi juga perlu dimasukkan/diperbarui ke file Excel rekapitulasi yang ada, atau cukup menghasilkan file `.docx` saja.

Setelah pengguna mengonfirmasi opsi, lanjutkan ke alur kerja eksekusi di bawah ini.

---

## Alur Kerja Hemat Token

### Langkah 1: Ekstraksi & Pemetaan Header (1 Kali Baca)
Jalankan skrip `scripts/split_ljk_pdf.py` yang ada di direktori skill ini untuk:
1. Merender halaman PDF menjadi **JPEG grayscale 130 DPI** (kualitas 82) ke folder `scratch/<kelas>/pages/` — ukuran file jauh lebih kecil dibanding PNG berwarna sehingga menghemat token pembacaan gambar.
2. Membuat **montase header** (`headers_montage_*.jpg`) yang hanya memotong 22% bagian atas halaman pertama setiap siswa dalam grid.
3. Baca **hanya** file `headers_montage_*.jpg` (1–2 gambar saja) untuk memetakan `s01..sN` ke **Nama Siswa** dan **Nomor Ujian**.

### Langkah 2: Pembacaan LJK Secara Batch & Transkripsi Langsung
- Baca gambar siswa secara paralel dalam batch kecil (**2–3 siswa per giliran** via `read_file`).
- Langsung catat/transkripsikan seluruh jawaban siswa ke dalam file JSON terstruktur `scratch/<kelas>/koreksi_data.json` sesuai skema di bawah.
- **Jangan pernah membaca ulang** gambar siswa yang sudah berhasil ditranskripsikan ke JSON.
- Jika terdapat bagian tulisan tangan yang meragukan atau kosong, catat apa adanya (mis. `"(kosong)"` atau `"(tidak terbaca)"`).

### Langkah 3: Validasi Skor & Pembuatan DOCX Hitam Putih A4
Jalankan skrip `scripts/build_koreksi_docx_bw.py`:
```powershell
python "<path-skill>/scripts/build_koreksi_docx_bw.py" --input "scratch/<kelas>/koreksi_data.json" --output "<Nama_File_Output>.docx"
```
Skrip ini secara otomatis:
- Menghitung ulang skor objektif (PG, PGK, Menjodohkan) dan menjumlahkan Isian & Uraian.
- Membandingkan hasil LJK dengan nilai Excel pembanding (jika disediakan) dan menandai selisihnya.
- Menghasilkan dokumen **DOCX Hitam Putih (Monokrom) Kertas A4**:
  - Margin A4 rapi (`1.5 cm` atas/bawah, `1.6 cm` kiri/kanan).
  - Tanpa warna mencolok: memakai hitam pekat (`#000000`), abu-abu tua (`#333333`) untuk header tabel, dan abu-abu sangat muda (`#F2F2F2`) untuk baris selang-seling agar hemat tinta dan tajam saat dicetak B&W.
  - Penanda status menggunakan teks tegas & simbol (`✓`, `✗`, **Tuntas**, **Belum**) alih-alih blok warna.
  - Opsional blok tanda tangan guru/kepala sekolah di akhir laporan.

### Langkah 4: Verifikasi Visual Sampel (Hemat Token)
- Konversi `.docx` ke PDF (via Word COM atau LibreOffice) lalu render **hanya 3–4 halaman sampel** (Halaman 1 Rekap, Halaman Analisis, dan 1–2 Halaman Siswa) ke gambar dengan `pymupdf`.
- Periksa sampel tersebut dengan `read_file` untuk memastikan tabel tidak terpotong dan halaman siswa pas.

---

## Skema JSON Input (`koreksi_data.json`)

Skrip `build_koreksi_docx_bw.py` mendukung bagian soal yang fleksibel (tidak semua jenjang harus memiliki semua 5 jenis soal; cukup isi bagian yang ada pada `keys` dan `students`):

```json
{
  "meta": {
    "judul": "LAPORAN HASIL KOREKSI DETAIL ASAS GANJIL",
    "mapel": "Pendidikan Agama Islam dan Budi Pekerti",
    "kelas": "III B",
    "jenjang": "SD",
    "sekolah": "SD Negeri 3 Talok",
    "tahun_ajaran": "2026/2027",
    "tanggal": "Senin, 30 November 2026",
    "kkm": 75.0,
    "layout": "detail",
    "include_analysis": true,
    "include_remedial": true,
    "include_signature": true,
    "guru_nama": ".........................",
    "guru_nip": ".........................",
    "kepsek_nama": ".........................",
    "kepsek_nip": "........................."
  },
  "keys": {
    "pg": {"1": "D", "2": "A"},
    "pgk": {"21": ["A", "B"]},
    "isian": {"26": "108"},
    "jodoh": {"31": "C"},
    "uraian": {"36": "Poin rubrik jawaban no 36"}
  },
  "weights": {
    "pg_max_per_item": 1,
    "pgk_max_per_item": 2,
    "isian_max_per_item": 2,
    "jodoh_max_per_item": 1,
    "uraian_max_per_item": 3
  },
  "students": [
    {
      "no": 1,
      "scan": "s01",
      "nama": "Nama Siswa",
      "excel": [12, 1, 2, 1, 2],
      "pg": {"1": "D", "2": "B"},
      "pgk": {"21": ["A"]},
      "isian": {"26": ["108", 2]},
      "jodoh": {"31": "C"},
      "uraian": {"36": ["Teks jawaban siswa", 2.5]},
      "note": ""
    }
  ]
}
```
Catatan:
- Jika jenjang lain (misal Kelas 1–2 SD atau SMP/SMA) hanya memiliki PG + Isian + Uraian, cukup kosongkan `{}` pada `pgk` dan `jodoh` di `keys`; skrip akan otomatis menyesuaikan kolom tabel rekapitulasi dan halaman siswa.
- `layout`: `"detail"` (1 halaman per siswa) atau `"ringkas"` (hanya rekap, analisis butir, daftar remedial/pengayaan, dan catatan butir salah per siswa).
