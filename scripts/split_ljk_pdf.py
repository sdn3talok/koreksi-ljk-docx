# -*- coding: utf-8 -*-
"""
Ekstrak PDF scan LJK siswa menjadi gambar grayscale hemat token + montase header.
Mendukung mode --inspect untuk pengecekan cepat jumlah halaman sebelum diproses.
"""

import argparse
import os
import math
import pymupdf
from PIL import Image, ImageDraw, ImageFont


def inspect_pdf(pdf_path):
    doc = pymupdf.open(pdf_path)
    total = len(doc)
    print(f"PDF: {pdf_path}")
    print(f"Total halaman: {total}")
    for pps in (2, 3, 4):
        if total % pps == 0:
            print(f"  -> Jika {pps} hal/siswa: {total // pps} siswa (habis dibagi)")
        else:
            print(f"  -> Jika {pps} hal/siswa: {total // pps} siswa + sisa {total % pps} halaman")


def split_pdf(pdf_path, out_dir, pages_per_student=4, dpi=130, header_ratio=0.22, jpeg_quality=82):
    os.makedirs(out_dir, exist_ok=True)
    students_dir = os.path.join(out_dir, "students")
    os.makedirs(students_dir, exist_ok=True)

    doc = pymupdf.open(pdf_path)
    total_pages = len(doc)
    num_students = math.ceil(total_pages / pages_per_student)

    print(f"Memproses {total_pages} halaman ({pages_per_student} hal/siswa -> {num_students} siswa)...")

    header_crops = []
    for s_idx in range(num_students):
        sid = f"s{s_idx + 1:02d}"
        start_p = s_idx * pages_per_student
        end_p = min(start_p + pages_per_student, total_pages)

        for offset, p_idx in enumerate(range(start_p, end_p), 1):
            page = doc[p_idx]
            pix = page.get_pixmap(dpi=dpi, colorspace=pymupdf.csGRAY)
            img = Image.frombytes("L", [pix.width, pix.height], pix.samples)
            out_img = os.path.join(students_dir, f"{sid}_p{offset}.jpg")
            img.save(out_img, format="JPEG", quality=jpeg_quality, optimize=True)

            if offset == 1:
                crop_h = int(img.height * header_ratio)
                crop = img.crop((0, 0, img.width, crop_h))
                # Tambahkan label ID scan di pojok kiri atas
                draw = ImageDraw.Draw(crop)
                draw.rectangle([4, 4, 72, 30], fill=0)
                draw.text((10, 10), sid, fill=255)
                header_crops.append((sid, crop))

    # Buat montase header (maks 15 header per gambar)
    batch_size = 15
    num_batches = math.ceil(len(header_crops) / batch_size)
    for b in range(num_batches):
        chunk = header_crops[b * batch_size : (b + 1) * batch_size]
        max_w = max(c.width for _, c in chunk)
        tot_h = sum(c.height + 6 for _, c in chunk)
        canvas = Image.new("L", (max_w, tot_h), 255)
        y = 0
        for _, crop in chunk:
            canvas.paste(crop, (0, y))
            y += crop.height + 6
        montage_path = os.path.join(out_dir, f"headers_montage_{b + 1}.jpg")
        canvas.save(montage_path, format="JPEG", quality=85, optimize=True)
        print(f"Montase header tersimpan: {montage_path}")

    print(f"Selesai! Gambar siswa tersimpan di: {students_dir}")


def main():
    parser = argparse.ArgumentParser(description="Split PDF scan LJK siswa menjadi JPEG grayscale hemat token.")
    parser.add_argument("--pdf", required=True, help="Path file PDF scan LJK")
    parser.add_argument("--inspect", action="store_true", help="Hanya cek jumlah halaman tanpa render")
    parser.add_argument("--out", default="scratch/ljk_extracted", help="Folder output")
    parser.add_argument("--pages-per-student", type=int, default=4, help="Jumlah halaman per siswa")
    parser.add_argument("--dpi", type=int, default=130, help="Resolusi render (default: 130)")
    parser.add_argument("--header-ratio", type=float, default=0.22, help="Rasio tinggi header halaman 1")
    args = parser.parse_args()

    if args.inspect:
        inspect_pdf(args.pdf)
    else:
        split_pdf(args.pdf, args.out, args.pages_per_student, args.dpi, args.header_ratio)


if __name__ == "__main__":
    main()
