# -*- coding: utf-8 -*-
"""
Generator laporan hasil koreksi LJK siswa dalam format DOCX Hitam Putih (Monokrom) Kertas A4.
Mendukung SD Kelas 1-6 maupun jenjang lainnya dengan komposisi soal fleksibel (PG, PGK, Isian, Jodoh, Uraian).
"""

import argparse
import json
import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

# Palet Hitam Putih / Monokrom (hemat tinta & tajam di printer B&W)
BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY = RGBColor(0x22, 0x22, 0x22)
MUTED_GRAY = RGBColor(0x55, 0x55, 0x55)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

HEX_BLACK = "1A1A1A"
HEX_HDR = "333333"
HEX_SUBHDR = "4D4D4D"
HEX_ZEBRA = "F2F2F2"
HEX_HIGHLIGHT = "E6E6E6"
HEX_WHITE = "FFFFFF"
HEX_BORDER = "444444"


def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=50, bottom=50, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color=HEX_BORDER, sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_no_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/>'
        f'<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def set_row_cant_split(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def set_row_header(row):
    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def set_col_widths(table, widths_cm):
    table.autofit = False
    for row in table.rows:
        for idx, width in enumerate(widths_cm):
            row.cells[idx].width = Cm(width)


def fmt_score(val):
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).replace(".", ",")


def fmt_dec2(val):
    return f"{val:.2f}".replace(".", ",")


def write_cell(cell, text, bold=False, italic=False, size=9, color=BLACK, align=WD_ALIGN_PARAGRAPH.LEFT, bg=None, margins=(40, 40, 65, 65)):
    cell.text = ""
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.08
    r = p.add_run(str(text))
    r.bold = bold
    r.italic = italic
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = color
    if bg:
        set_cell_shading(cell, bg)
    set_cell_margins(cell, *margins)


def add_heading_bar(doc, text, size=12, space_before=10, space_after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(
        f'<w:pBdr {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="10" w:space="3" w:color="000000"/>'
        f"</w:pBdr>"
    )
    pPr.append(pBdr)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = BLACK
    return p


def add_page_number_footer(section, footer_label):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r1 = p.add_run(f"{footer_label}  |  Halaman ")
    r1.font.name = "Calibri"
    r1.font.size = Pt(8.5)
    r1.font.color.rgb = MUTED_GRAY

    for xml in [
        f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>',
        f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>',
        f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>',
    ]:
        r2 = p.add_run()
        r2.font.name = "Calibri"
        r2.font.size = Pt(8.5)
        r2.font.color.rgb = MUTED_GRAY
        r2._r.append(parse_xml(xml))


def score_pgk(ans, key):
    if not ans:
        return 0
    if len(ans) > len(key):
        hits = sum(1 for a in ans if a in key)
        return max(0, hits - (len(ans) - len(key)))
    return sum(1 for a in ans if a in key)


def compute_scores(data):
    keys = data["keys"]
    weights = data.get("weights", {})
    pg_w = weights.get("pg_max_per_item", 1)
    pgk_w = weights.get("pgk_max_per_item", 2)
    isi_w = weights.get("isian_max_per_item", 2)
    jdh_w = weights.get("jodoh_max_per_item", 1)
    ura_w = weights.get("uraian_max_per_item", 3)

    pg_keys = {int(k): v for k, v in keys.get("pg", {}).items()}
    pgk_keys = {int(k): v for k, v in keys.get("pgk", {}).items()}
    isi_keys = {int(k): v for k, v in keys.get("isian", {}).items()}
    jdh_keys = {int(k): v for k, v in keys.get("jodoh", {}).items()}
    ura_keys = {int(k): v for k, v in keys.get("uraian", {}).items()}

    max_pg = len(pg_keys) * pg_w
    max_pgk = len(pgk_keys) * pgk_w
    max_isi = len(isi_keys) * isi_w
    max_jdh = len(jdh_keys) * jdh_w
    max_ura = len(ura_keys) * ura_w
    max_total = max_pg + max_pgk + max_isi + max_jdh + max_ura

    has_excel = any("excel" in s and s["excel"] is not None for s in data["students"])

    for s in data["students"]:
        s_pg = {int(k): v for k, v in s.get("pg", {}).items()}
        s_pgk = {int(k): v for k, v in s.get("pgk", {}).items()}
        s_isi = {int(k): v for k, v in s.get("isian", {}).items()}
        s_jdh = {int(k): v for k, v in s.get("jodoh", {}).items()}
        s_ura = {int(k): v for k, v in s.get("uraian", {}).items()}

        sc_pg = sum(pg_w for q, k in pg_keys.items() if s_pg.get(q) == k)
        sc_pgk = sum(score_pgk(s_pgk.get(q, []), k) for q, k in pgk_keys.items())
        sc_isi = sum(s_isi.get(q, ["", 0])[1] for q in isi_keys)
        sc_jdh = sum(jdh_w for q, k in jdh_keys.items() if s_jdh.get(q) == k)
        sc_ura = sum(s_ura.get(q, ["", 0])[1] for q in ura_keys)

        s["_pg"] = s_pg
        s["_pgk"] = s_pgk
        s["_isi"] = s_isi
        s["_jdh"] = s_jdh
        s["_ura"] = s_ura
        s["_scores"] = [sc_pg, sc_pgk, sc_isi, sc_jdh, sc_ura]
        s["_total"] = sum(s["_scores"])
        s["_nilai"] = round((s["_total"] / max_total) * 100, 2) if max_total > 0 else 0.0

        if has_excel and s.get("excel"):
            s["_excel_total"] = sum(s["excel"])
            s["_excel_nilai"] = round((s["_excel_total"] / max_total) * 100, 2) if max_total > 0 else 0.0
            s["_has_diff"] = s["_scores"] != s["excel"]
        else:
            s["_excel_total"] = None
            s["_excel_nilai"] = None
            s["_has_diff"] = False

    return {
        "pg": pg_keys, "pgk": pgk_keys, "isian": isi_keys, "jodoh": jdh_keys, "uraian": ura_keys,
        "max": [max_pg, max_pgk, max_isi, max_jdh, max_ura],
        "max_total": max_total,
        "weights": (pg_w, pgk_w, isi_w, jdh_w, ura_w),
        "has_excel": has_excel,
    }


def build_docx(data, out_path):
    info = compute_scores(data)
    meta = data["meta"]
    kkm = float(meta.get("kkm", 75.0))
    students = sorted(data["students"], key=lambda x: x["no"])
    n_students = len(students)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.5)
    sec.bottom_margin = Cm(1.5)
    sec.left_margin = Cm(1.6)
    sec.right_margin = Cm(1.6)
    add_page_number_footer(sec, f"Koreksi {meta.get('mapel', '')} Kelas {meta.get('kelas', '')}")

    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10)
    normal.font.color.rgb = BLACK

    W = 17.8  # 21.0 - 3.2 cm

    # ================= KOP / BANNER HITAM PUTIH =================
    t_banner = doc.add_table(rows=1, cols=1)
    t_banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(t_banner, color="000000", sz="12")
    set_col_widths(t_banner, [W])
    c = t_banner.rows[0].cells[0]
    set_cell_shading(c, HEX_ZEBRA)
    set_cell_margins(c, top=120, bottom=120, left=160, right=160)

    p1 = c.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(2)
    r1 = p1.add_run(meta.get("judul", "LAPORAN HASIL KOREKSI DETAIL"))
    r1.bold = True
    r1.font.size = Pt(14)
    r1.font.color.rgb = BLACK

    p2 = c.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(2)
    r2 = p2.add_run(f"{meta.get('mapel', '')} — Kelas {meta.get('kelas', '')} ({meta.get('jenjang', '')}) | {n_students} Siswa")
    r2.bold = True
    r2.font.size = Pt(11)
    r2.font.color.rgb = DARK_GRAY

    p3 = c.add_paragraph()
    p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p3.paragraph_format.space_before = Pt(0)
    p3.paragraph_format.space_after = Pt(0)
    r3 = p3.add_run(f"{meta.get('sekolah', '')}  |  Tahun Ajaran {meta.get('tahun_ajaran', '')}  |  {meta.get('tanggal', '')}")
    r3.font.size = Pt(9.5)
    r3.font.color.rgb = MUTED_GRAY

    # ================= 1. RINGKASAN STATISTIK =================
    add_heading_bar(doc, "1. Ringkasan Statistik Kelas", space_before=10)
    vals = [s["_nilai"] for s in students]
    tuntas_n = sum(1 for v in vals if v >= kkm)
    top_s = max(students, key=lambda x: x["_nilai"])
    low_s = min(students, key=lambda x: x["_nilai"])

    stat_tbl = doc.add_table(rows=3, cols=4)
    stat_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(stat_tbl)
    set_col_widths(stat_tbl, [4.6, 4.3, 4.6, 4.3])

    stat_rows = [
        ("Jumlah Peserta", f"{n_students} Siswa", "KKM / Skor Maks.", f"{fmt_dec2(kkm)} / {fmt_score(info['max_total'])}"),
        ("Rata-rata Nilai (LJK)", fmt_dec2(sum(vals) / n_students) if n_students else "0,00", "Ketuntasan KKM", f"{tuntas_n} Tuntas / {n_students - tuntas_n} Belum"),
        ("Nilai Tertinggi", f"{fmt_dec2(top_s['_nilai'])} ({top_s['nama']})", "Nilai Terendah", f"{fmt_dec2(low_s['_nilai'])} ({low_s['nama']})"),
    ]
    for idx, (k1, v1, k2, v2) in enumerate(stat_rows):
        row = stat_tbl.rows[idx]
        set_row_cant_split(row)
        write_cell(row.cells[0], k1, bold=True, size=9, bg=HEX_ZEBRA)
        write_cell(row.cells[1], v1, size=9)
        write_cell(row.cells[2], k2, bold=True, size=9, bg=HEX_ZEBRA)
        write_cell(row.cells[3], v2, size=9)

    # ================= 2. REKAPITULASI NILAI =================
    add_heading_bar(doc, "2. Rekapitulasi Nilai Seluruh Siswa", space_before=10)

    active_sections = []
    sec_labels = [("PG", 0), ("PGK", 1), ("Isi", 2), ("Jdh", 3), ("Ura", 4)]
    for lbl, idx in sec_labels:
        if info["max"][idx] > 0:
            active_sections.append((lbl, idx, info["max"][idx]))

    cols_hdr = ["No", "Nama Siswa"] + [f"{lbl}\n/{fmt_score(mx)}" for lbl, _, mx in active_sections] + ["Tot\nLJK", "Nilai\nLJK"]
    if info["has_excel"]:
        cols_hdr += ["Nilai\nExcel"]
    cols_hdr += ["Status\nKKM", "Catatan"]

    # Hitung lebar kolom dinamis agar tepat 17.8 cm
    n_sec = len(active_sections)
    sec_w = 0.95
    fixed_w = 0.85 + 2.9 + (n_sec * sec_w) + 1.15 + 1.45 + (1.45 if info["has_excel"] else 0) + 1.65
    cat_w = max(2.2, round(W - fixed_w, 2))
    # Pastikan jumlah presisi 17.8 cm
    rec_widths = [0.85, 2.9] + [sec_w] * n_sec + [1.15, 1.45] + ([1.45] if info["has_excel"] else []) + [1.65, cat_w]
    diff_w = round(W - sum(rec_widths), 2)
    rec_widths[1] = round(rec_widths[1] + diff_w, 2)

    rec_tbl = doc.add_table(rows=n_students + 1, cols=len(cols_hdr))
    rec_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(rec_tbl)

    r0 = rec_tbl.rows[0]
    set_row_header(r0)
    set_row_cant_split(r0)
    for j, h in enumerate(cols_hdr):
        write_cell(r0.cells[j], h, bold=True, size=8.2, color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HDR)

    for i, s in enumerate(students, 1):
        row = rec_tbl.rows[i]
        set_row_cant_split(row)
        bg = HEX_HIGHLIGHT if s["_has_diff"] else (HEX_ZEBRA if i % 2 == 0 else HEX_WHITE)
        tuntas = s["_nilai"] >= kkm
        st_txt = "Tuntas" if tuntas else "Belum"
        cat_txt = s.get("note") or ("Sesuai Excel" if info["has_excel"] else "-")

        row_vals = [str(s["no"]), s["nama"]]
        for _, idx, _ in active_sections:
            row_vals.append(fmt_score(s["_scores"][idx]))
        row_vals.append(fmt_score(s["_total"]))
        row_vals.append(fmt_dec2(s["_nilai"]))
        if info["has_excel"]:
            row_vals.append(fmt_dec2(s["_excel_nilai"]) if s["_excel_nilai"] is not None else "-")
        row_vals.extend([st_txt, cat_txt])

        for j, v in enumerate(row_vals):
            al = WD_ALIGN_PARAGRAPH.LEFT if j in (1, len(row_vals) - 1) else WD_ALIGN_PARAGRAPH.CENTER
            bld = j in (1, len(row_vals) - 2) or (j == len(row_vals) - (4 if info["has_excel"] else 3))
            write_cell(row.cells[j], v, bold=bld, size=8.1, align=al, bg=bg, margins=(30, 30, 45, 45))

    set_col_widths(rec_tbl, rec_widths)

    # ================= 3. DAFTAR REMEDIAL & PENGAYAAN (OPSIONAL) =================
    if meta.get("include_remedial", True):
        remedial = [s for s in students if s["_nilai"] < kkm]
        tuntas_list = [s for s in students if s["_nilai"] >= kkm]
        add_heading_bar(doc, "3. Daftar Tuntas & Remedial", space_before=10)
        rem_tbl = doc.add_table(rows=2, cols=2)
        rem_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(rem_tbl)
        set_col_widths(rem_tbl, [5.0, 12.8])
        write_cell(rem_tbl.rows[0].cells[0], f"Tuntas / Pengayaan ({len(tuntas_list)} Siswa)", bold=True, size=8.5, bg=HEX_ZEBRA)
        write_cell(rem_tbl.rows[0].cells[1], ", ".join(f"{s['nama']} ({fmt_dec2(s['_nilai'])})" for s in tuntas_list) or "-", size=8.5)
        write_cell(rem_tbl.rows[1].cells[0], f"Belum Tuntas / Remedial ({len(remedial)} Siswa)", bold=True, size=8.5, bg=HEX_ZEBRA)
        write_cell(rem_tbl.rows[1].cells[1], ", ".join(f"{s['nama']} ({fmt_dec2(s['_nilai'])})" for s in remedial) or "-", size=8.5)

    # ================= 4. ANALISIS BUTIR SOAL (OPSIONAL) =================
    if meta.get("include_analysis", True):
        doc.add_page_break()
        add_heading_bar(doc, "4. Analisis Ketuntasan Butir Soal", space_before=0)

        items = []
        pg_w, pgk_w, isi_w, jdh_w, ura_w = info["weights"]
        for q, k in sorted(info["pg"].items()):
            sc = sum(pg_w for s in students if s["_pg"].get(q) == k)
            mx = n_students * pg_w
            items.append((q, "PG", k, f"{fmt_score(sc)}/{fmt_score(mx)}", (sc / mx * 100) if mx else 0))
        for q, k in sorted(info["pgk"].items()):
            sc = sum(score_pgk(s["_pgk"].get(q, []), k) for s in students)
            mx = n_students * pgk_w
            items.append((q, "PGK", ",".join(k), f"{fmt_score(sc)}/{fmt_score(mx)}", (sc / mx * 100) if mx else 0))
        for q, k in sorted(info["isian"].items()):
            sc = sum(s["_isi"].get(q, ["", 0])[1] for s in students)
            mx = n_students * isi_w
            items.append((q, "Isian", k, f"{fmt_score(sc)}/{fmt_score(mx)}", (sc / mx * 100) if mx else 0))
        for q, k in sorted(info["jodoh"].items()):
            sc = sum(jdh_w for s in students if s["_jdh"].get(q) == k)
            mx = n_students * jdh_w
            items.append((q, "Jodoh", k, f"{fmt_score(sc)}/{fmt_score(mx)}", (sc / mx * 100) if mx else 0))
        for q, k in sorted(info["uraian"].items()):
            sc = sum(s["_ura"].get(q, ["", 0])[1] for s in students)
            mx = n_students * ura_w
            items.append((q, "Uraian", f"Rubrik (0–{ura_w})", f"{fmt_score(sc)}/{fmt_score(mx)}", (sc / mx * 100) if mx else 0))

        half = (len(items) + 1) // 2
        ia_tbl = doc.add_table(rows=half + 1, cols=11)
        ia_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(ia_tbl)
        ia_widths = [0.9, 1.35, 2.95, 1.4, 1.9, 0.8, 0.9, 1.35, 2.95, 1.4, 1.9]
        ia_hdr = ["No", "Tipe", "Kunci / Rubrik", "Skor", "Serap %", "", "No", "Tipe", "Kunci / Rubrik", "Skor", "Serap %"]
        r0 = ia_tbl.rows[0]
        set_row_header(r0)
        set_row_cant_split(r0)
        for j, h in enumerate(ia_hdr):
            if j == 5:
                write_cell(r0.cells[j], "", size=8, bg=HEX_WHITE)
            else:
                write_cell(r0.cells[j], h, bold=True, size=8, color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HDR)

        for idx in range(half):
            row = ia_tbl.rows[idx + 1]
            set_row_cant_split(row)
            bg_r = HEX_ZEBRA if (idx + 1) % 2 == 0 else HEX_WHITE
            for off, item_idx in [(0, idx), (6, idx + half)]:
                if item_idx < len(items):
                    q, tp, ky, sc, pct = items[item_idx]
                    p_str = f"{pct:.1f}%".replace(".", ",")
                    p_bg = HEX_HIGHLIGHT if pct < 40 else bg_r
                    write_cell(row.cells[off + 0], str(q), bold=True, size=8, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(28, 28, 40, 40))
                    write_cell(row.cells[off + 1], tp, size=8, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(28, 28, 40, 40))
                    write_cell(row.cells[off + 2], ky, size=7.8, bg=bg_r, margins=(28, 28, 40, 40))
                    write_cell(row.cells[off + 3], sc, size=8, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(28, 28, 40, 40))
                    write_cell(row.cells[off + 4], p_str, bold=(pct < 40 or pct >= 75), size=8, align=WD_ALIGN_PARAGRAPH.CENTER, bg=p_bg, margins=(28, 28, 40, 40))
                else:
                    for k in range(5):
                        write_cell(row.cells[off + k], "", size=8, bg=HEX_WHITE)
            write_cell(row.cells[5], "", size=8, bg=HEX_WHITE, margins=(20, 20, 10, 10))
        set_col_widths(ia_tbl, ia_widths)

    # ================= 5. RINCIAN PER SISWA =================
    layout = meta.get("layout", "detail")
    if layout == "detail":
        for s in students:
            doc.add_page_break()
            _render_student_detail_page(doc, s, info, kkm)
    else:
        doc.add_page_break()
        add_heading_bar(doc, "5. Ringkasan Catatan Kesalahan Per Siswa", space_before=0)
        for s in students:
            _render_student_compact(doc, s, info, kkm)

    # ================= 6. BLOK TANDA TANGAN (OPSIONAL) =================
    if meta.get("include_signature", True):
        p_sp = doc.add_paragraph()
        p_sp.paragraph_format.space_before = Pt(14)
        sig_tbl = doc.add_table(rows=1, cols=2)
        sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_no_borders(sig_tbl)
        set_col_widths(sig_tbl, [8.9, 8.9])
        set_row_cant_split(sig_tbl.rows[0])

        c_left = sig_tbl.rows[0].cells[0]
        c_right = sig_tbl.rows[0].cells[1]
        for cell, role, nama, nip in [
            (c_left, "Mengetahui,\nKepala Sekolah", meta.get("kepsek_nama", "........................."), meta.get("kepsek_nip", ".........................")),
            (c_right, f"Talok, {meta.get('tanggal', '................')}\nGuru Mata Pelajaran", meta.get("guru_nama", "........................."), meta.get("guru_nip", ".........................")),
        ]:
            cell.text = ""
            for i, line in enumerate(role.split("\n")):
                p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(2)
                r = p.add_run(line)
                r.font.size = Pt(9.5)
            p_gap = cell.add_paragraph()
            p_gap.paragraph_format.space_before = Pt(28)
            p_gap.paragraph_format.space_after = Pt(2)
            p_gap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rn = p_gap.add_run(nama)
            rn.bold = True
            rn.underline = True
            rn.font.size = Pt(9.5)
            p_nip = cell.add_paragraph()
            p_nip.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_nip.paragraph_format.space_before = Pt(0)
            p_nip.paragraph_format.space_after = Pt(0)
            rnip = p_nip.add_run(f"NIP. {nip}")
            rnip.font.size = Pt(9)

    doc.save(out_path)
    print(f"DOCX Hitam Putih A4 berhasil disimpan: {out_path}")


def _render_student_detail_page(doc, s, info, kkm):
    hdr_tbl = doc.add_table(rows=2, cols=4)
    hdr_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(hdr_tbl, color="000000", sz="6")
    set_col_widths(hdr_tbl, [4.6, 4.4, 4.4, 4.4])

    r0 = hdr_tbl.rows[0]
    set_row_cant_split(r0)
    c_title = r0.cells[0].merge(r0.cells[3])
    scan_lbl = f"  (LJK: {s['scan']})" if s.get("scan") else ""
    write_cell(c_title, f"No. Ujian {s['no']:02d}  —  {s['nama']}{scan_lbl}", bold=True, size=11, color=WHITE, bg=HEX_BLACK, margins=(60, 60, 90, 90))

    r1 = hdr_tbl.rows[1]
    set_row_cant_split(r1)
    sc = s["_scores"]
    mx = info["max"]
    st_txt = "TUNTAS" if s["_nilai"] >= kkm else "BELUM TUNTAS"
    part1 = " | ".join(f"{lbl} {fmt_score(sc[idx])}/{fmt_score(mx[idx])}" for lbl, idx in [("PG", 0), ("PGK", 1), ("Isi", 2)] if mx[idx] > 0)
    part2 = " | ".join(f"{lbl} {fmt_score(sc[idx])}/{fmt_score(mx[idx])}" for lbl, idx in [("Jdh", 3), ("Ura", 4)] if mx[idx] > 0)
    write_cell(r1.cells[0], part1 or "-", bold=True, size=8.5, bg=HEX_ZEBRA)
    write_cell(r1.cells[1], part2 or "-", bold=True, size=8.5, bg=HEX_ZEBRA)
    write_cell(r1.cells[2], f"Total: {fmt_score(s['_total'])}/{fmt_score(info['max_total'])} ({fmt_dec2(s['_nilai'])})", bold=True, size=8.8, bg=HEX_ZEBRA)
    ex_str = f"Excel: {fmt_dec2(s['_excel_nilai'])} | " if s["_excel_nilai"] is not None else ""
    write_cell(r1.cells[3], f"{ex_str}{st_txt}", bold=True, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HIGHLIGHT if s["_nilai"] < kkm else HEX_ZEBRA)

    if s.get("note"):
        pn = doc.add_paragraph()
        pn.paragraph_format.space_before = Pt(3)
        pn.paragraph_format.space_after = Pt(2)
        rn = pn.add_run(f"Catatan: {s['note']}")
        rn.italic = True
        rn.bold = True
        rn.font.size = Pt(8.5)

    # PG
    if info["pg"]:
        pg_qs = sorted(info["pg"].keys())
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(f"Pilihan Ganda (Skor: {fmt_score(sc[0])}/{fmt_score(mx[0])})")
        r.bold = True
        r.font.size = Pt(9.5)

        half = (len(pg_qs) + 1) // 2
        pg_tbl = doc.add_table(rows=half + 1, cols=9)
        pg_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(pg_tbl)
        for j, h in enumerate(["No", "Jawab", "Kunci", "Ket", "", "No", "Jawab", "Kunci", "Ket"]):
            write_cell(pg_tbl.rows[0].cells[j], h, bold=True, size=8, color=WHITE if j != 4 else BLACK, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_SUBHDR if j != 4 else HEX_WHITE)
        set_row_header(pg_tbl.rows[0])
        set_row_cant_split(pg_tbl.rows[0])

        for idx in range(half):
            row = pg_tbl.rows[idx + 1]
            set_row_cant_split(row)
            bg_r = HEX_ZEBRA if (idx + 1) % 2 == 0 else HEX_WHITE
            for off, q_idx in [(0, idx), (5, idx + half)]:
                if q_idx < len(pg_qs):
                    q = pg_qs[q_idx]
                    ans = s["_pg"].get(q, "-")
                    key = info["pg"][q]
                    ok = ans == key
                    write_cell(row.cells[off + 0], str(q), bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(24, 24, 35, 35))
                    write_cell(row.cells[off + 1], ans, bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(24, 24, 35, 35))
                    write_cell(row.cells[off + 2], key, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(24, 24, 35, 35))
                    write_cell(row.cells[off + 3], "✓ Benar" if ok else "✗ Salah", bold=not ok, size=8.0, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HIGHLIGHT if not ok else bg_r, margins=(24, 24, 35, 35))
                else:
                    for k in range(4):
                        write_cell(row.cells[off + k], "", size=8, bg=HEX_WHITE)
            write_cell(row.cells[4], "", size=8, bg=HEX_WHITE, margins=(20, 20, 10, 10))
        set_col_widths(pg_tbl, [1.0, 2.3, 2.3, 2.9, 0.8, 1.0, 2.3, 2.3, 2.9])

    # PGK & Jodoh side-by-side jika keduanya ada, atau sendiri-sendiri
    if info["pgk"] and info["jodoh"]:
        pgk_qs = sorted(info["pgk"].keys())
        jdh_qs = sorted(info["jodoh"].keys())
        rows_n = max(len(pgk_qs), len(jdh_qs))
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(f"PG Kompleks ({fmt_score(sc[1])}/{fmt_score(mx[1])})   &   Menjodohkan ({fmt_score(sc[3])}/{fmt_score(mx[3])})")
        r.bold = True
        r.font.size = Pt(9.5)

        t24 = doc.add_table(rows=rows_n + 1, cols=9)
        t24.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t24)
        for j, h in enumerate(["No", "Jawab PGK", "Kunci", "Skor", "", "No", "Jawab", "Kunci", "Ket"]):
            write_cell(t24.rows[0].cells[j], h, bold=True, size=8, color=WHITE if j != 4 else BLACK, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_SUBHDR if j != 4 else HEX_WHITE)
        set_row_header(t24.rows[0])
        set_row_cant_split(t24.rows[0])

        for idx in range(rows_n):
            row = t24.rows[idx + 1]
            set_row_cant_split(row)
            bg_r = HEX_ZEBRA if (idx + 1) % 2 == 0 else HEX_WHITE
            if idx < len(pgk_qs):
                q = pgk_qs[idx]
                ans = s["_pgk"].get(q, [])
                key = info["pgk"][q]
                sc_p = score_pgk(ans, key)
                write_cell(row.cells[0], str(q), bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(26, 26, 35, 35))
                write_cell(row.cells[1], ", ".join(ans) if ans else "-", bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(26, 26, 35, 35))
                write_cell(row.cells[2], ", ".join(key), size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(26, 26, 35, 35))
                write_cell(row.cells[3], f"{sc_p} / {info['weights'][1]}", bold=(sc_p < info['weights'][1]), size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HIGHLIGHT if sc_p < info['weights'][1] else bg_r, margins=(26, 26, 35, 35))
            write_cell(row.cells[4], "", size=8, bg=HEX_WHITE, margins=(20, 20, 10, 10))
            if idx < len(jdh_qs):
                q = jdh_qs[idx]
                ans = s["_jdh"].get(q, "-")
                key = info["jodoh"][q]
                ok = ans == key
                write_cell(row.cells[5], str(q), bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(26, 26, 35, 35))
                write_cell(row.cells[6], ans, bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(26, 26, 35, 35))
                write_cell(row.cells[7], key, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r, margins=(26, 26, 35, 35))
                write_cell(row.cells[8], "✓ Benar" if ok else "✗ Salah", bold=not ok, size=8.0, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HIGHLIGHT if not ok else bg_r, margins=(26, 26, 35, 35))
        set_col_widths(t24, [0.9, 2.7, 2.5, 2.4, 0.8, 0.9, 2.5, 2.5, 2.6])

    # Isian
    if info["isian"]:
        isi_qs = sorted(info["isian"].keys())
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(f"Isian Singkat (Skor: {fmt_score(sc[2])}/{fmt_score(mx[2])})")
        r.bold = True
        r.font.size = Pt(9.5)

        t3 = doc.add_table(rows=len(isi_qs) + 1, cols=4)
        t3.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t3)
        for j, h in enumerate(["No", "Jawaban Siswa (LJK)", "Kunci Jawaban", "Skor"]):
            write_cell(t3.rows[0].cells[j], h, bold=True, size=8, color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_SUBHDR)
        set_row_header(t3.rows[0])
        set_row_cant_split(t3.rows[0])
        for idx, q in enumerate(isi_qs):
            row = t3.rows[idx + 1]
            set_row_cant_split(row)
            bg_r = HEX_ZEBRA if (idx + 1) % 2 == 0 else HEX_WHITE
            ans_txt, sc_i = s["_isi"].get(q, ["(kosong)", 0])
            write_cell(row.cells[0], str(q), bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r)
            write_cell(row.cells[1], ans_txt, size=8.2, bg=bg_r)
            write_cell(row.cells[2], info["isian"][q], size=8.2, bg=bg_r)
            write_cell(row.cells[3], f"{fmt_score(sc_i)} / {info['weights'][2]}", bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HIGHLIGHT if sc_i == 0 else bg_r)
        set_col_widths(t3, [1.0, 8.3, 6.2, 2.3])

    # Uraian
    if info["uraian"]:
        ura_qs = sorted(info["uraian"].keys())
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        r = p.add_run(f"Uraian (Skor: {fmt_score(sc[4])}/{fmt_score(mx[4])})")
        r.bold = True
        r.font.size = Pt(9.5)

        t5 = doc.add_table(rows=len(ura_qs) + 1, cols=4)
        t5.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(t5)
        for j, h in enumerate(["No", "Jawaban Siswa (LJK)", "Poin Kunci Rubrik", "Skor"]):
            write_cell(t5.rows[0].cells[j], h, bold=True, size=8, color=WHITE, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_SUBHDR)
        set_row_header(t5.rows[0])
        set_row_cant_split(t5.rows[0])
        for idx, q in enumerate(ura_qs):
            row = t5.rows[idx + 1]
            set_row_cant_split(row)
            bg_r = HEX_ZEBRA if (idx + 1) % 2 == 0 else HEX_WHITE
            ans_txt, sc_u = s["_ura"].get(q, ["(kosong)", 0])
            write_cell(row.cells[0], str(q), bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=bg_r)
            write_cell(row.cells[1], ans_txt, size=8.1, bg=bg_r)
            write_cell(row.cells[2], info["uraian"][q], size=7.8, color=MUTED_GRAY, bg=bg_r)
            write_cell(row.cells[3], f"{fmt_score(sc_u)} / {info['weights'][4]}", bold=True, size=8.2, align=WD_ALIGN_PARAGRAPH.CENTER, bg=HEX_HIGHLIGHT if sc_u == 0 else bg_r)
        set_col_widths(t5, [1.0, 9.5, 5.0, 2.3])


def _render_student_compact(doc, s, info, kkm):
    wrong_pg = [f"{q}({s['_pg'].get(q,'-')}≠{k})" for q, k in sorted(info["pg"].items()) if s["_pg"].get(q) != k]
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(f"{s['no']:02d}. {s['nama']} — Nilai: {fmt_dec2(s['_nilai'])} ({'Tuntas' if s['_nilai'] >= kkm else 'Belum'})")
    r1.bold = True
    r1.font.size = Pt(9.5)
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(4)
    r2 = p2.add_run("PG Salah: " + (", ".join(wrong_pg) if wrong_pg else "Tidak ada"))
    r2.font.size = Pt(8.5)
    r2.font.color.rgb = MUTED_GRAY


def main():
    parser = argparse.ArgumentParser(description="Buat laporan koreksi DOCX hitam putih kertas A4.")
    parser.add_argument("--input", required=True, help="Path file JSON koreksi_data.json")
    parser.add_argument("--output", required=True, help="Path file DOCX output")
    args = parser.parse_args()

    with open(args.input, "r", encoding="utf-8") as f:
        data = json.load(f)
    build_docx(data, args.output)


if __name__ == "__main__":
    main()
