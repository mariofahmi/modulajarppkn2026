#!/usr/bin/env python3
"""
Generator Modul Ajar Resmi UNIROW Tuban (Kurikulum OBE 2026)
Menghasilkan dokumen Word (.docx) A4 Portrait dengan:
- Cover A4 biru tenang (#122B52 / #25538C / #76AEE0)
- Identitas Mata Kuliah & Peta Pembelajaran OBE
- 14 Kegiatan Belajar (Minggu 1-7 & 9-15) berbasis RPS OBE
- Kajian Jurnal Terkini, Studi Kasus (Case Method) & LKM 4 Langkah
- Evaluasi UTS & UAS, Glosarium, Daftar Pustaka, dan Lembar Pengesahan ber-TTD

Karya: Mario Fahmi Syahrial
"""

import argparse
import json
import os
import re
import sys
import docx
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(SCRIPT_DIR)
ASSETS_DIR = os.path.join(SKILL_DIR, "assets")

NAVY = RGBColor(0x12, 0x2B, 0x52)
ROYAL = RGBColor(0x25, 0x53, 0x8C)
SKY = RGBColor(0x76, 0xAE, 0xE0)
DARK_TEXT = RGBColor(0x1E, 0x29, 0x3B)
MUTED = RGBColor(0x47, 0x55, 0x69)


def set_cell_shading(cell, fill_hex):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def parse_rps_docx(rps_path):
    """Ekstrak identitas, CPL/CPMK, pustaka, dan 14 pertemuan inti dari RPS .docx."""
    doc = docx.Document(rps_path)
    data = {
        "nama_mk": os.path.splitext(os.path.basename(rps_path))[0].replace("_", " "),
        "kode_mk": "-",
        "rumpun": "Mata Kuliah Keilmuan dan Keterampilan (MKK)",
        "sks": "2 SKS",
        "semester": "Semester I",
        "prodi": "S1 Pendidikan Pancasila dan Kewarganegaraan",
        "fakultas": "FKIP UNIROW Tuban",
        "pengembang": "Tim Pengampu Mata Kuliah",
        "koordinator": "Dwi Wahyu Kartikasari, M.Pd.",
        "kaprodi": "Mario Fahmi Syahrial, M.Pd. (NIDN: 0725068902)",
        "prasyarat": "Tidak ada",
        "deskripsi": "",
        "cpl": "",
        "cpmk": "",
        "pustaka_utama": [],
        "pustaka_pendukung": [],
        "pustaka_jurnal": [],
        "kegiatan_belajar": [],
        "glosarium": [],
    }

    if doc.tables:
        t0 = doc.tables[0]
        for r_idx, row in enumerate(t0.rows):
            cells = [c.text.strip() for c in row.cells]
            joined = " | ".join(cells)
            if r_idx == 3 and len(cells) >= 5:
                if cells[0]:
                    data["nama_mk"] = cells[0].replace("\n", " ").strip()
                if cells[1]:
                    data["kode_mk"] = cells[1].replace("\n", " ").strip()
                if cells[2]:
                    data["rumpun"] = cells[2].replace("\n", " ").strip()
                if cells[3]:
                    data["sks"] = f"{cells[3].strip()} SKS" if "SKS" not in cells[3].upper() else cells[3].strip()
                if cells[4]:
                    data["semester"] = f"Semester {cells[4].strip()}" if "semester" not in cells[4].lower() else cells[4].strip()
            low = joined.lower()
            if "deskripsi singkat" in low and len(cells) > 1:
                data["deskripsi"] = cells[-1]
            elif "utama" in cells[0].lower() or (len(cells) > 1 and cells[1].lower() == "utama"):
                raw = cells[-1]
                data["pustaka_utama"] = [x.strip() for x in raw.splitlines() if x.strip()]
            elif "pendukung" in cells[0].lower() or (len(cells) > 1 and cells[1].lower() == "pendukung"):
                raw = cells[-1]
                data["pustaka_pendukung"] = [x.strip() for x in raw.splitlines() if x.strip()]
            elif "dosen pengampu" in low and len(cells) > 1:
                if cells[-1]:
                    data["pengembang"] = cells[-1].replace("\n", ", ")
            elif "prasyarat" in low and len(cells) > 1:
                if cells[-1]:
                    data["prasyarat"] = cells[-1]

    if len(doc.tables) > 1:
        t1 = doc.tables[1]
        kb_counter = 0
        for row in t1.rows[2:]:
            cells = [c.text.strip() for c in row.cells]
            if not cells or not cells[0].isdigit():
                continue
            mg = int(cells[0])
            if mg in (8, 16):
                continue
            kb_counter += 1
            sub_cpmk = cells[1] if len(cells) > 1 else f"Sub-CPMK {kb_counter}"
            indikator = cells[2] if len(cells) > 2 else "-"
            metode = cells[4] if len(cells) > 4 else "Kuliah Interaktif & Case Method"
            materi_raw = cells[6] if len(cells) > 6 else sub_cpmk
            bobot = cells[7] if len(cells) > 7 else "3"
            judul = re.sub(r"\s+", " ", materi_raw.split("\n")[0])[:95].upper()
            data["kegiatan_belajar"].append({
                "kb_no": kb_counter,
                "minggu": mg,
                "judul": judul,
                "sub_cpmk": sub_cpmk,
                "indikator": indikator,
                "metode_waktu": metode.replace("\n", " | "),
                "bobot_pustaka": f"Bobot: {bobot}% | Rujukan sesuai RPS",
                "pendahuluan": f"Kegiatan Belajar {kb_counter} (Minggu ke-{mg}) membahas {materi_raw} untuk mencapai {sub_cpmk}.",
                "materi": [
                    {
                        "subjudul": f"1. Landasan Konseptual {judul.title()}",
                        "isi": [
                            f"Pembahasan ini menguraikan konsep fundamental mengenai {materi_raw} secara sistematis dan berbasis capaian pembelajaran OBE 2026.",
                            "Mahasiswa diarahkan untuk mengaitkan teori inti dengan dinamika empiris di masyarakat dan satuan pendidikan."
                        ],
                    }
                ],
                "kajian_jurnal": {
                    "judul": f"Integrasi Riset Terkini: {judul.title()}",
                    "ringkasan": "Kajian literatur jurnal nasional terakreditasi SINTA dan internasional bereputasi terkait implementasi topik pada pembelajaran PPKn kontemporer."
                },
                "studi_kasus": {
                    "judul": f"Studi Kasus Kontekstual: {judul.title()}",
                    "narasi": f"Analisis problematika aktual yang berkaitan dengan {materi_raw} di lingkungan sekolah maupun masyarakat Indonesia.",
                    "langkah_lkm": [
                        "Langkah 1 (Identifikasi Masalah): Rumuskan pokok persoalan faktual dan aktor yang terlibat.",
                        "Langkah 2 (Analisis Teoretis & Regulatif): Bedah kasus menggunakan kerangka konsep dan regulasi yang relevan.",
                        "Langkah 3 (Perumusan Solusi): Susun rekomendasi penyelesaian yang objektif dan aplikatif.",
                        "Langkah 4 (Refleksi & Aksi): Tarik nilai karakter Pancasila/kewarganegaraan yang dapat diterapkan."
                    ],
                },
                "rangkuman": [
                    f"Pokok bahasan utama meliputi {materi_raw}.",
                    f"Target kompetensi yang dicapai adalah {sub_cpmk}."
                ],
                "latihan": [
                    f"Analisislah urgensi {materi_raw} dalam konteks pendidikan kewarganegaraan saat ini (C4).",
                    f"Evaluasilah tantangan implementasi konsep tersebut di lapangan dan berikan rekomendasi solusi berbasis bukti (C5)."
                ],
            })
    return data


def add_cover_page(doc, data):
    """Membangun halaman sampul biru tenang A4."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Cm(16.5)
    set_cell_shading(cell, "122B52")
    set_cell_margins(cell, top=420, bottom=420, left=360, right=360)

    p_top = cell.paragraphs[0]
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_top = p_top.add_run("MODUL AJAR PERKULIAHAN • KURIKULUM OBE 2026")
    r_top.font.name = "Cambria"
    r_top.font.size = Pt(11)
    r_top.font.bold = True
    r_top.font.color.rgb = SKY

    logo_path = os.path.join(ASSETS_DIR, "logo_unirow.png")
    if os.path.exists(logo_path):
        p_logo = cell.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before = Pt(18)
        p_logo.paragraph_format.space_after = Pt(18)
        p_logo.add_run().add_picture(logo_path, width=Cm(3.2))

    p_title = cell.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(10)
    r_title = p_title.add_run(data.get("nama_mk", "MODUL AJAR").upper())
    r_title.font.name = "Cambria"
    r_title.font.size = Pt(22)
    r_title.font.bold = True
    r_title.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    p_meta = cell.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.space_after = Pt(24)
    r_meta = p_meta.add_run(
        f"Kode MK: {data.get('kode_mk', '-')}  |  {data.get('sks', '-')}  |  {data.get('semester', '-')}"
    )
    r_meta.font.name = "Cambria"
    r_meta.font.size = Pt(11.5)
    r_meta.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)

    p_author = cell.add_paragraph()
    p_author.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_author.paragraph_format.space_before = Pt(24)
    p_author.paragraph_format.space_after = Pt(28)
    r_a1 = p_author.add_run("Disusun oleh:\n")
    r_a1.font.name = "Cambria"
    r_a1.font.size = Pt(10.5)
    r_a1.font.color.rgb = SKY
    r_a2 = p_author.add_run(data.get("pengembang", "Tim Pengampu Mata Kuliah"))
    r_a2.font.name = "Cambria"
    r_a2.font.size = Pt(13)
    r_a2.font.bold = True
    r_a2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    p_inst = cell.add_paragraph()
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.space_before = Pt(36)
    r_i = p_inst.add_run(
        f"{data.get('prodi', 'PROGRAM STUDI S1 PPKn').upper()}\n"
        f"{data.get('fakultas', 'FAKULTAS KEGURUAN DAN ILMU PENDIDIKAN').upper()}\n"
        "UNIVERSITAS PGRI RONGGOLAWE (UNIROW) TUBAN\n2026"
    )
    r_i.font.name = "Cambria"
    r_i.font.size = Pt(10.5)
    r_i.font.bold = True
    r_i.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE1)

    doc.add_page_break()


def generate_modul_docx(data, output_path):
    doc = docx.Document()
    for s in doc.sections:
        s.page_width = Cm(21.0)
        s.page_height = Cm(29.7)
        s.top_margin = Cm(2.2)
        s.bottom_margin = Cm(2.2)
        s.left_margin = Cm(2.4)
        s.right_margin = Cm(2.2)

    normal = doc.styles["Normal"]
    normal.font.name = "Cambria"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = DARK_TEXT

    for lvl, sz, col in (("Heading 1", 13, NAVY), ("Heading 2", 11.5, ROYAL), ("Heading 3", 10.5, DARK_TEXT)):
        st = doc.styles[lvl]
        st.font.name = "Cambria"
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.color.rgb = col

    # 1. Cover
    add_cover_page(doc, data)

    # 2. Identitas & Peta OBE
    doc.add_heading("IDENTITAS MATA KULIAH & PETA PEMBELAJARAN OBE", level=1)
    id_rows = [
        ("Parameter", f"Keterangan Resmi (Sesuai RPS {data.get('kode_mk', '')})"),
        ("Nama Mata Kuliah / Kode", f"{data.get('nama_mk', '-')} / {data.get('kode_mk', '-')}"),
        ("Rumpun / Bobot / Semester", f"{data.get('rumpun', '-')} / {data.get('sks', '-')} / {data.get('semester', '-')}"),
        ("Program Studi / Fakultas", f"{data.get('prodi', '-')} / {data.get('fakultas', '-')}"),
        ("Pengembang RPS & Modul", data.get("pengembang", "Tim Pengampu Mata Kuliah")),
        ("Koordinator RMK / UJM", data.get("koordinator", "Dwi Wahyu Kartikasari, M.Pd.")),
        ("Ketua Program Studi", data.get("kaprodi", "Mario Fahmi Syahrial, M.Pd. (NIDN: 0725068902)")),
        ("Mata Kuliah Prasyarat", data.get("prasyarat", "Tidak ada")),
        ("Formula Penilaian UNIROW", "NA = (1P + 2TGS + 3UTS + 4UAS) / 10"),
    ]
    tbl = doc.add_table(rows=len(id_rows), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    for idx, (k, v) in enumerate(id_rows):
        c0, c1 = tbl.rows[idx].cells
        set_cell_margins(c0, 65, 65, 110, 110)
        set_cell_margins(c1, 65, 65, 110, 110)
        if idx == 0:
            set_cell_shading(c0, "122B52")
            set_cell_shading(c1, "122B52")
            r0 = c0.paragraphs[0].add_run(k)
            r1 = c1.paragraphs[0].add_run(v)
            for r in (r0, r1):
                r.font.bold = True
                r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        else:
            set_cell_shading(c0, "F1F5F9")
            r0 = c0.paragraphs[0].add_run(k)
            r0.font.bold = True
            c1.paragraphs[0].add_run(v)

    if data.get("deskripsi"):
        doc.add_heading("Deskripsi Singkat Mata Kuliah", level=2)
        doc.add_paragraph(data["deskripsi"])

    doc.add_heading("Pedoman Penilaian Resmi UNIROW Tuban", level=2)
    doc.add_paragraph(
        "Nilai Akhir (NA) dihitung menggunakan formula baku UNIROW: NA = (1P + 2TGS + 3UTS + 4UAS) / 10, "
        "dengan bobot Presensi/Partisipasi (P) 10%, Tugas & LKM Case Method (TGS) 20%, UTS 30%, dan UAS 40%."
    )

    # 3. 14 Kegiatan Belajar
    for kb in data.get("kegiatan_belajar", []):
        doc.add_page_break()
        doc.add_heading(f"KEGIATAN BELAJAR {kb['kb_no']} (MINGGU KE-{kb['minggu']}): {kb['judul']}", level=1)
        spec_rows = [
            ("Komponen RPS OBE", "Uraian Spesifikasi Pembelajaran"),
            ("Sub-CPMK", kb.get("sub_cpmk", "-")),
            ("Indikator Ketercapaian", kb.get("indikator", "-")),
            ("Metode & Alokasi Waktu", kb.get("metode_waktu", "-")),
            ("Bobot Penilaian & Pustaka", kb.get("bobot_pustaka", "-")),
        ]
        stbl = doc.add_table(rows=len(spec_rows), cols=2)
        set_table_borders(stbl)
        for idx, (k, v) in enumerate(spec_rows):
            c0, c1 = stbl.rows[idx].cells
            set_cell_margins(c0, 55, 55, 100, 100)
            set_cell_margins(c1, 55, 55, 100, 100)
            if idx == 0:
                set_cell_shading(c0, "25538C")
                set_cell_shading(c1, "25538C")
                for c, txt in ((c0, k), (c1, v)):
                    r = c.paragraphs[0].add_run(txt)
                    r.font.bold = True
                    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            else:
                set_cell_shading(c0, "EFF6FF")
                r0 = c0.paragraphs[0].add_run(k)
                r0.font.bold = True
                c1.paragraphs[0].add_run(v)

        doc.add_heading("A. Pendahuluan dan Tujuan Pembelajaran", level=2)
        doc.add_paragraph(kb.get("pendahuluan", ""))

        doc.add_heading("B. Uraian Materi Pembelajaran", level=2)
        for sec in kb.get("materi", []):
            doc.add_heading(sec.get("subjudul", ""), level=3)
            for para in sec.get("isi", []):
                doc.add_paragraph(para)

        doc.add_heading("C. Integrasi Riset & Kajian Jurnal Terkini", level=2)
        kj = kb.get("kajian_jurnal", {})
        jtbl = doc.add_table(rows=1, cols=1)
        set_table_borders(jtbl, color="25538C", sz="6")
        jc = jtbl.cell(0, 0)
        set_cell_shading(jc, "EFF6FF")
        set_cell_margins(jc, 90, 90, 140, 140)
        rj = jc.paragraphs[0].add_run(f"KAJIAN JURNAL TERKINI: {kj.get('judul', '-')}\n")
        rj.font.bold = True
        rj.font.color.rgb = NAVY
        jc.paragraphs[0].add_run(kj.get("ringkasan", ""))

        doc.add_heading("D. Studi Kasus Mendalam (Case Method) & Lembar Kerja Mahasiswa (LKM)", level=2)
        sk = kb.get("studi_kasus", {})
        p_sk = doc.add_paragraph()
        r_sk = p_sk.add_run(f"Kasus: {sk.get('judul', '-')}\n")
        r_sk.font.bold = True
        p_sk.add_run(sk.get("narasi", ""))
        for step in sk.get("langkah_lkm", []):
            doc.add_paragraph(step, style="List Bullet")

        doc.add_heading("E. Rangkuman Materi", level=2)
        for item in kb.get("rangkuman", []):
            doc.add_paragraph(item, style="List Bullet")

        doc.add_heading("F. Latihan dan Evaluasi Mandiri (HOTS)", level=2)
        for idx_q, q in enumerate(kb.get("latihan", []), 1):
            doc.add_paragraph(f"{idx_q}. {q}")

    # 4. Daftar Pustaka & Lembar Pengesahan
    doc.add_page_break()
    doc.add_heading("DAFTAR PUSTAKA & LEMBAR PENGESAHAN", level=1)
    if data.get("pustaka_utama"):
        doc.add_heading("A. Pustaka Utama", level=2)
        for p in data["pustaka_utama"]:
            doc.add_paragraph(p, style="List Bullet")
    if data.get("pustaka_pendukung"):
        doc.add_heading("B. Pustaka Pendukung", level=2)
        for p in data["pustaka_pendukung"]:
            doc.add_paragraph(p, style="List Bullet")
    if data.get("pustaka_jurnal"):
        doc.add_heading("C. Jurnal Ilmiah Terindeks (Scopus & SINTA)", level=2)
        for p in data["pustaka_jurnal"]:
            doc.add_paragraph(p, style="List Bullet")

    doc.add_heading("Lembar Pengesahan Modul Ajar", level=2)
    sig_tbl = doc.add_table(rows=1, cols=2)
    sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(sig_tbl, color="CBD5E1", sz="4")
    left_c, right_c = sig_tbl.rows[0].cells
    for cell, role, nama, ttd_file in (
        (left_c, "Mengetahui,\nKetua Program Studi PPKn", "Mario Fahmi Syahrial, M.Pd.\nNIDN. 0725068902", "ttd_mario_fahmi.png"),
        (right_c, "Diperiksa & Divalidasi,\nKoordinator RMK / UJM Prodi", "Dwi Wahyu Kartikasari, M.Pd.\nNIDN. 0706048901", "ttd_dwi_wahyu.png"),
    ):
        set_cell_margins(cell, 100, 100, 120, 120)
        p1 = cell.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.add_run(role)
        ttd_path = os.path.join(ASSETS_DIR, ttd_file)
        p_img = cell.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if os.path.exists(ttd_path):
            p_img.add_run().add_picture(ttd_path, width=Cm(3.0))
        else:
            p_img.add_run("\n\n")
        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_n = p2.add_run(nama)
        r_n.font.bold = True

    os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
    doc.save(output_path)
    print(f"[OK] Modul Ajar tersimpan di: {output_path}")


def main():
    parser = argparse.ArgumentParser(description="Generator Modul Ajar OBE 2026 UNIROW Tuban")
    parser.add_argument("rps", nargs="?", help="Path ke file RPS (.docx)")
    parser.add_argument("--json", help="Path ke file data JSON modul ajar")
    parser.add_argument("-o", "--output", required=True, help="Path file output Modul Ajar (.docx)")
    args = parser.parse_args()

    if args.json:
        with open(args.json, "r", encoding="utf-8") as f:
            data = json.load(f)
    elif args.rps:
        data = parse_rps_docx(args.rps)
    else:
        parser.error("Berikan path file RPS (.docx) atau opsi --json.")

    generate_modul_docx(data, args.output)


if __name__ == "__main__":
    main()
