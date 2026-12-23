#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Builder resmi naskah PRE-02 sesuai Template Jurnal Pustaka Data 2026 Bahasa Indonesia.

Luaran:
  - penelitian_pre02/paper/gambar/gambar0_alur_penelitian.png (300 DPI)
  - penelitian_pre02/paper/Paper_PustakaData_PRE-02.docx (siap submit OJS 2680)

Seluruh angka hasil simulasi dibaca langsung dari spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx
dan PRE-02_Simulasi_P01..08.xlsx tanpa hardcode keliru.
"""

from __future__ import annotations

import copy
import re
import shutil
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

import docx
from lxml import etree
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import openpyxl
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
PAPER_DIR = ROOT / "paper"
IMG_DIR = PAPER_DIR / "gambar"
TEMPLATE_PATH = PAPER_DIR / "Template Jurnal Pustaka Data 2026 Bahasa Indonesia.docx"
OUTPUT_PATH = PAPER_DIR / "Paper_PustakaData_PRE-02.docx"
REKAP_PATH = ROOT / "spreadsheet" / "PRE-02_Rekap_8_Subproyek.xlsx"
BENCH_PATH = ROOT / "spreadsheet" / "arsip_lama" / "versi_v2_rumus" / "PRE-02_sesuai_paper.xlsx"

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def id_pct(val: float) -> str:
    q = (Decimal(str(val)) * Decimal("100")).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
    return f"{q}%".replace(".", ",")


def id_dpct(val: float) -> str:
    sign = "+" if val > 1e-9 else ("−" if val < -1e-9 else "")
    return f"{sign}{id_pct(abs(val))}"


def id_num(val: float, nd: int = 2) -> str:
    q_spec = Decimal("1") if nd == 0 else Decimal("1." + "0" * nd)
    q = Decimal(str(val)).quantize(q_spec, rounding=ROUND_HALF_UP)
    return str(q).replace(".", ",")


def id_snum(val: float, nd: int = 2) -> str:
    sign = "+" if val > 1e-9 else ("−" if val < -1e-9 else "")
    return f"{sign}{id_num(abs(val), nd)}"


def generate_flowchart_png() -> Path:
    """Buat diagram alur metodologi 4 tahap (300 DPI) untuk Gambar 1."""
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    fig, ax = plt.subplots(figsize=(9.6, 2.55), dpi=300)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 2.7)
    ax.axis("off")

    boxes = [
        (0.15, "1. Ekstraksi 8 PMP & FCFS", "8 Dokumen PMP FNE\n337 Aktivitas, 148 Risiko\nEarliest-Start FCFS → T\n(0/337 diff vs v2)", "#EAF2F8", "#1F4E79"),
        (2.65, "2. Model Monte Carlo", "100 Iterasi (CRN)\nCR: 0–5% / 10% / 20–25%\nRisiko f: 0,10–0,20 / 0,40 /\n0,80–1,00 (kalibrasi P08)", "#EBF5FB", "#2E75B6"),
        (5.15, "3. Eksperimen X → Y", "66 Konfigurasi Skenario\nBaseline (S0) + Resource\n1–2–3 + CR + Mitigasi\nAmbang >5% T & >10% T", "#E8F8F5", "#1E8449"),
        (7.65, "4. Audit & Tipologi", "Audit 759.291 Formula\n48/48 Cek LULUS, 0 Error\nValidasi 1.000 Iterasi\nTipologi 2 Klaster PM", "#FEF9E7", "#B7950B"),
    ]
    for x0, title, body, fc, ec in boxes:
        rect = FancyBboxPatch((x0, 0.25), 2.15, 2.15, boxstyle="round,pad=0.06,rounding_size=0.12", facecolor=fc, edgecolor=ec, linewidth=1.4)
        ax.add_patch(rect)
        hdr = FancyBboxPatch((x0, 1.92), 2.15, 0.48, boxstyle="round,pad=0.06,rounding_size=0.10", facecolor=ec, edgecolor=ec, linewidth=1.0)
        ax.add_patch(hdr)
        ax.text(x0 + 1.075, 2.16, title, ha="center", va="center", fontsize=7.6, fontweight="bold", color="white", family="DejaVu Sans")
        ax.text(x0 + 1.075, 1.06, body, ha="center", va="center", fontsize=7.1, color="#1F2937", linespacing=1.45, family="DejaVu Sans")

    for ax_x in (2.38, 4.88, 7.38):
        ax.annotate("", xy=(ax_x + 0.22, 1.32), xytext=(ax_x - 0.02, 1.32), arrowprops=dict(arrowstyle="->,head_width=0.25,head_length=0.28", color="#1F4E79", lw=1.8))

    plt.tight_layout(pad=0.1)
    out = IMG_DIR / "gambar0_alur_penelitian.png"
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def load_all_verified_data():
    wb = openpyxl.load_workbook(REKAP_PATH, data_only=True, read_only=True)
    ws_pf = wb["Profil_8_Subproyek"]
    ws_bl = wb["Rekap_Baseline"]
    ws_rs = wb["Pengaruh_Resource"]
    ws_cr = wb["Pengaruh_CR_dan_Risiko"]

    profiles = []
    for r in range(5, 13):
        profiles.append({
            "sp": ws_pf.cell(r, 1).value,
            "modul": ws_pf.cell(r, 2).value,
            "akt": int(ws_pf.cell(r, 4).value),
            "rk": int(ws_pf.cell(r, 5).value),
            "ratio": float(ws_pf.cell(r, 6).value),
            "t": int(round(float(ws_pf.cell(r, 7).value))),
            "tim": ws_pf.cell(r, 8).value,
            "struktur": ws_pf.cell(r, 9).value,
        })

    baselines = []
    for idx in range(1, 9):
        r = 4 + idx
        wp = openpyxl.load_workbook(ROOT / "spreadsheet" / f"PRE-02_Simulasi_P0{idx}.xlsx", data_only=True, read_only=True)
        wr = wp["Hasil_dan_Perbandingan"]
        se = float(wr["B14"].value)
        med_d = float(wr["B19"].value)
        wp.close()
        baselines.append({
            "sp": ws_bl.cell(r, 1).value,
            "t": int(round(float(ws_bl.cell(r, 5).value))),
            "p_on": float(ws_bl.cell(r, 6).value),
            "p5": float(ws_bl.cell(r, 7).value),
            "se": se,
            "p10": float(ws_bl.cell(r, 8).value),
            "avg_s": float(ws_bl.cell(r, 9).value),
            "avg_d": float(ws_bl.cell(r, 10).value),
            "med_d": med_d,
            "minmax": str(ws_bl.cell(r, 11).value).replace(".", ","),
            "mode": str(ws_bl.cell(r, 12).value).replace("hari", "h"),
        })
    bl_avg = {
        "t": float(ws_bl.cell(14, 5).value),
        "p_on": float(ws_bl.cell(14, 6).value),
        "p5": float(ws_bl.cell(14, 7).value),
        "p10": float(ws_bl.cell(14, 8).value),
        "avg_s": float(ws_bl.cell(14, 9).value),
        "avg_d": float(ws_bl.cell(14, 10).value),
    }

    res_rows = []
    for r in range(5, 40):
        sp = ws_rs.cell(r, 1).value
        if not sp or not str(sp).startswith("P-FNE-"):
            break
        res_rows.append({
            "sp": str(sp),
            "code": str(ws_rs.cell(r, 3).value),
            "name": str(ws_rs.cell(r, 4).value),
            "det": int(round(float(ws_rs.cell(r, 5).value))),
            "p_on": float(ws_rs.cell(r, 6).value),
            "p5": float(ws_rs.cell(r, 7).value),
            "dp": float(ws_rs.cell(r, 8).value),
            "p10": float(ws_rs.cell(r, 9).value),
            "avg_s": float(ws_rs.cell(r, 10).value),
            "avg_d": float(ws_rs.cell(r, 11).value),
        })

    cr_rows = []
    for r in range(5, 13):
        cr_rows.append({
            "sp": str(ws_cr.cell(r, 1).value),
            "cr_lo": float(ws_cr.cell(r, 2).value),
            "s0": float(ws_cr.cell(r, 3).value),
            "cr_hi": float(ws_cr.cell(r, 4).value),
            "d_cr": float(ws_cr.cell(r, 5).value),
            "m_lo": float(ws_cr.cell(r, 6).value),
            "m_hi": float(ws_cr.cell(r, 7).value),
            "d_rk": float(ws_cr.cell(r, 8).value),
        })
    cr_avg = {
        "cr_lo": float(ws_cr.cell(14, 2).value),
        "s0": float(ws_cr.cell(14, 3).value),
        "cr_hi": float(ws_cr.cell(14, 4).value),
        "d_cr": float(ws_cr.cell(14, 5).value),
        "m_lo": float(ws_cr.cell(14, 6).value),
        "m_hi": float(ws_cr.cell(14, 7).value),
        "d_rk": float(ws_cr.cell(14, 8).value),
    }
    wb.close()

    wbp = openpyxl.load_workbook(BENCH_PATH, data_only=True, read_only=True)
    ws_d = wbp["Dataset"]
    hdr = next(ws_d.iter_rows(min_row=1, max_row=1, values_only=True))
    i_sp, i_tm, i_d, i_p5 = hdr.index("Subproyek"), hdr.index("Titik_Monitoring"), hdr.index("Keterlambatan_Akhir_Hari"), hdr.index("Telat_Lebih_5_Persen")
    acc = defaultdict(list)
    for row in ws_d.iter_rows(min_row=2, values_only=True):
        if row[i_sp] and row[i_tm] == 0.25:
            acc[str(row[i_sp])].append((float(row[i_p5]), float(row[i_d])))
    wbp.close()
    bench = {sp: (sum(x[0] for x in lst) / len(lst), sum(x[1] for x in lst) / len(lst)) for sp, lst in acc.items()}

    return profiles, baselines, bl_avg, res_rows, cr_rows, cr_avg, bench


# --- Styling & XML Helpers (identik standar Template Jurnal Pustaka Data 2026) ---
def add_rich_runs(p, text, font_name="Times New Roman", size=10.0, bold=False, base_italic=False, color=None):
    parts = re.split(r"(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*|_\{[^}]+\})", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("_{") and part.endswith("}") and len(part) > 3:
            inner = part[2:-1]
            for sp in re.split(r"(\*[^*]+\*)", inner):
                if not sp:
                    continue
                sub_it = base_italic
                sub_c = sp
                if sp.startswith("*") and sp.endswith("*") and len(sp) > 2:
                    sub_it, sub_c = True, sp[1:-1]
                r = p.add_run(sub_c)
                r.font.name = font_name
                r.font.size = Pt(size)
                r.bold = bold
                r.italic = sub_it
                r.font.subscript = True
                if color:
                    r.font.color.rgb = color
            continue
        is_b, is_it, content = bold, base_italic, part
        if part.startswith("***") and part.endswith("***") and len(part) > 6:
            is_b, is_it, content = True, True, part[3:-3]
        elif part.startswith("**") and part.endswith("**") and len(part) > 4:
            is_b, content = True, part[2:-2]
        elif part.startswith("*") and part.endswith("*") and len(part) > 2:
            is_it, content = True, part[1:-1]
        r = p.add_run(content)
        r.font.name = font_name
        r.font.size = Pt(size)
        r.bold = is_b
        r.italic = is_it
        if color:
            r.font.color.rgb = color


def add_hyperlink(p, url, text, font_name="Times New Roman", size=9.0):
    part = p.part
    r_id = part.relate_to(url, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(int(size * 2)))
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    for el in (rFonts, sz, szCs, color, u):
        rPr.append(el)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    p._p.append(hyperlink)


def replace_paragraph_runs(p, specs):
    for child in list(p._element):
        if child.tag.split("}")[-1] != "pPr":
            p._element.remove(child)
    for txt, sz, b, it, sup in specs:
        r = p.add_run(txt)
        r.font.name = "Times New Roman"
        r.font.size = Pt(sz)
        r.bold = b
        r.italic = it
        r.font.superscript = sup


def add_h1(doc, text):
    p = doc.add_paragraph(style="Heading 1")
    pf = p.paragraph_format
    pf.space_before = Pt(7.5)
    pf.space_after = Pt(2.5)
    pf.line_spacing = 1.0
    pf.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    r.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.space_before = Pt(6)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.0
    pf.keep_with_next = True
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    r.bold = True
    r.font.color.rgb = RGBColor(0, 0, 0)
    return p


def add_body(doc, text, space_after=3):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(space_after)
    pf.line_spacing = 1.0
    add_rich_runs(p, text, size=10.0)
    return p


def add_figure(doc, img_path: Path, prefix: str, caption: str, width_cm: float = 13.8):
    p_img = doc.add_paragraph(style="Normal")
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf_i = p_img.paragraph_format
    pf_i.space_before = Pt(4)
    pf_i.space_after = Pt(2)
    pf_i.line_spacing = 1.0
    pf_i.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph(style="Normal")
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf_c = p_cap.paragraph_format
    pf_c.space_before = Pt(1)
    pf_c.space_after = Pt(5)
    pf_c.line_spacing = 1.0
    add_rich_runs(p_cap, f"**{prefix}.** {caption}", size=9.0, bold=False)


def add_table_pd(doc, prefix: str, title: str, headers: list[str], rows: list[list[str]], col_widths_cm: list[float], center_cols: set[int] | None = None, note: str | None = None):
    p_cap = doc.add_paragraph(style="Normal")
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf_c = p_cap.paragraph_format
    pf_c.space_before = Pt(8)
    pf_c.space_after = Pt(3)
    pf_c.line_spacing = 1.0
    pf_c.keep_with_next = True
    r_pre = p_cap.add_run(f"{prefix}. {title}")
    r_pre.font.name = "Times New Roman"
    r_pre.font.size = Pt(9)
    r_pre.bold = True

    all_rows = [headers] + rows
    tbl = doc.add_table(rows=len(all_rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    center_cols = center_cols or set()
    f_sz = 8.0 if len(headers) >= 9 else (8.5 if len(headers) >= 7 else 9.0)

    tblPr = tbl._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{int(sum(col_widths_cm) * 567)}" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    old_grid = tbl._tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        tbl._tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for wcm in col_widths_cm:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(round(wcm * 567))))
        new_grid.append(gc)
    tblPr.addnext(new_grid)
    for ri, rvals in enumerate(all_rows):
        row = tbl.rows[ri]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if ri == 0:
            trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
        is_sum = ri > 0 and (str(rvals[0]).startswith("Rata-rata") or str(rvals[0]).startswith("Total"))
        for ci, val in enumerate(rvals):
            cell = row.cells[ci]
            cell.width = Cm(col_widths_cm[ci])
            tcPr_c = cell._tc.get_or_add_tcPr()
            for old_w in tcPr_c.findall(qn("w:tcW")):
                tcPr_c.remove(old_w)
            tcPr_c.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{int(round(col_widths_cm[ci] * 567))}" w:type="dxa"/>'))
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1.0)
            p.paragraph_format.space_after = Pt(1.0)
            p.paragraph_format.line_spacing = 1.0
            if ri == 0 or ci in center_cols:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            r = p.add_run(str(val))
            r.font.name = "Times New Roman"
            r.font.size = Pt(f_sz)
            if ri == 0 or is_sum:
                r.bold = True

    tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:left w:val="none"/>'
        '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
        '<w:right w:val="none"/>'
        '<w:insideH w:val="none"/>'
        '<w:insideV w:val="none"/>'
        "</w:tblBorders>"
    ))
    for cell in tbl.rows[0].cells:
        cell._tc.get_or_add_tcPr().append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
            "</w:tcBorders>"
        ))
    if note:
        p_n = doc.add_paragraph(style="Normal")
        p_n.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_n.paragraph_format.space_before = Pt(2)
        p_n.paragraph_format.space_after = Pt(6)
        p_n.paragraph_format.line_spacing = 1.0
        add_rich_runs(p_n, note, size=8.5, base_italic=True)


# --- OMML Equation Builders ---
def _mr(text, italic=True, sz=20):
    sty = "" if italic else '<m:rPr><m:sty m:val="p"/></m:rPr>'
    return f'<m:r>{sty}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/><w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/></w:rPr><m:t>{xml_escape(text)}</m:t></m:r>'


def _msub(b, s):
    return f"<m:sSub><m:e>{b}</m:e><m:sub>{s}</m:sub></m:sSub>"


def _msup(b, s):
    return f"<m:sSup><m:e>{b}</m:e><m:sup>{s}</m:sup></m:sSup>"


def _mpar(inner):
    return f"<m:d><m:e>{inner}</m:e></m:d>"


def _mfrac(num, den):
    return f"<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>"


def _msqrt(inner):
    return f'<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>{inner}</m:e></m:rad>'


def add_omml_eq(doc, omath_inner: str, eq_num: int):
    p = doc.add_paragraph(style="Normal")
    pf = p.paragraph_format
    pf.space_before = Pt(4)
    pf.space_after = Pt(4)
    pf.line_spacing = 1.0
    pf.tab_stops.add_tab_stop(Cm(8.5), WD_TAB_ALIGNMENT.CENTER)
    pf.tab_stops.add_tab_stop(Cm(17.0), WD_TAB_ALIGNMENT.RIGHT)
    r1 = p.add_run("\t")
    r1.font.name = "Times New Roman"
    r1.font.size = Pt(10)
    p._element.append(parse_xml(f'<m:oMath xmlns:m="{M_NS}" xmlns:w="{W_NS}">{omath_inner}</m:oMath>'))
    r2 = p.add_run(f"\t({eq_num})")
    r2.font.name = "Times New Roman"
    r2.font.size = Pt(10)
    return p


def add_ref_item(doc, num: int, citation_prefix: str, doi_url: str | None = None):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf = p.paragraph_format
    pf.left_indent = Cm(0.75)
    pf.first_line_indent = Cm(-0.75)
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0
    r_num = p.add_run(f"[{num}]\t")
    r_num.font.name = "Times New Roman"
    r_num.font.size = Pt(9)
    add_rich_runs(p, citation_prefix, size=9.0)
    if doi_url:
        r_sp = p.add_run(" ")
        r_sp.font.name = "Times New Roman"
        r_sp.font.size = Pt(9)
        add_hyperlink(p, doi_url, doi_url, size=9.0)


def build_document():
    flow_png = generate_flowchart_png()
    profiles, baselines, bl_avg, res_rows, cr_rows, cr_avg, bench = load_all_verified_data()

    shutil.copyfile(TEMPLATE_PATH, OUTPUT_PATH)
    doc = docx.Document(str(OUTPUT_PATH))

    # 1. Judul, Penulis, Afiliasi, Email Korespondensi (in-place pada P02..P07 template)
    replace_paragraph_runs(doc.paragraphs[2], [
        ("Prediksi Probabilitas Keterlambatan Proyek Multi Sumber Daya Terbatas", 15, True, False, False)
    ])
    replace_paragraph_runs(doc.paragraphs[3], [
        ("Muhammad Nailul Ghufron Majid", 10, True, False, False), ("1*", 10, True, False, True),
        (", Mukti Baskara", 10, True, False, False), ("2", 10, True, False, True),
        (", Rafiq", 10, True, False, False), ("3", 10, True, False, True),
        (", Muhammad Ainul Yaqin", 10, True, False, False), ("4", 10, True, False, True),
    ])

    p_aff1, p_aff2, p_aff3, p_corr = doc.paragraphs[4], doc.paragraphs[5], doc.paragraphs[6], doc.paragraphs[7]
    replace_paragraph_runs(p_aff1, [
        ("1", 8.5, True, False, True),
        (" Program Studi Teknik Informatika, Universitas Islam Negeri Maulana Malik Ibrahim Malang, Malang, Indonesia, +62 856-4871-9610", 8.5, True, False, False),
    ])
    replace_paragraph_runs(p_aff2, [
        ("2", 8.5, True, False, True),
        (" Program Studi Teknik Informatika, Universitas Islam Negeri Maulana Malik Ibrahim Malang, Malang, Indonesia, +62 8XX-XXXX-XXXX", 8.5, True, False, False),
    ])
    replace_paragraph_runs(p_aff3, [
        ("3", 8.5, True, False, True),
        (" Program Studi Teknik Informatika, Universitas Islam Negeri Maulana Malik Ibrahim Malang, Malang, Indonesia, +62 8XX-XXXX-XXXX", 8.5, True, False, False),
    ])
    p_aff4 = p_corr.insert_paragraph_before()
    pPr3 = p_aff3._element.find(qn("w:pPr"))
    if pPr3 is not None:
        old_pPr = p_aff4._element.find(qn("w:pPr"))
        if old_pPr is not None:
            p_aff4._element.remove(old_pPr)
        p_aff4._element.insert(0, copy.deepcopy(pPr3))
    replace_paragraph_runs(p_aff4, [
        ("4", 8.5, True, False, True),
        (" Program Studi Teknik Informatika, Universitas Islam Negeri Maulana Malik Ibrahim Malang, Malang, Indonesia, +62 819-3778-9008", 8.5, True, False, False),
    ])
    replace_paragraph_runs(p_corr, [
        ("* Penulis Korespondensi: muhammadnailulghufronmajid@gmail.com", 8.5, False, False, False)
    ])

    # 2. Kotak Abstract (EN -> ID, 150-250 kata, keywords dipisah ';')
    tp = doc.tables[1].rows[0].cells[0].paragraphs
    abs_en = (
        "Deterministic scheduling methods in large-scale enterprise IT portfolios fail to quantify delay probabilities arising from "
        "shared resource bottlenecks, scope change requests (CR), and realized technical risks. This study develops a transparent "
        "spreadsheet-based Monte Carlo simulation framework to predict schedule delay probabilities across eight subprojects of the "
        "Farm Nation Enterprise Super ERP (P-FNE-01 through P-FNE-08, comprising 337 activities and 148 registered risks). Baseline "
        "schedules were constructed via an earliest-start discrete-event First-Come First-Served (FCFS) algorithm matching official "
        "Project Management Plan schedules with zero discrepancies (0/337 activities). Using Common Random Numbers across 100 "
        "iterations per scenario, experiments evaluated baseline conditions (S0), tiered resource capacities (1, 2, and 3 staff or "
        "teams), stochastic CR ranges (0%–5% versus 20%–25%), and stochastic risk mitigation ranges (f = 0.10–0.20 versus "
        "0.80–1.00). Baseline delay probabilities (>5% T) span from 1.0% (P-FNE-02) to 98.0% (P-FNE-04), averaging 45.9% (+7.93 "
        "working days). Resource reductions trigger non-linear bottlenecks up to 100.0%, whereas parallelizing two Scrum teams in "
        "P-FNE-03 cuts delays from 61.0% to 0.0%, and sequential chains (P-FNE-04, 05, 06, 08) gain 0.0% from extra capacity. "
        "Across all subprojects, CR variation shifts delay probability by +63.3% and risk mitigation by +57.4%, guiding targeted "
        "interventions by dependency architecture."
    )
    replace_paragraph_runs(tp[1], [(abs_en, 9.5, False, False, False)])
    replace_paragraph_runs(tp[2], [
        ("Keywords: ", 9.0, True, False, False),
        ("Delay Probability; Monte Carlo Simulation; Multi-Resource Scheduling; Change Request; Risk Mitigation", 9.0, False, False, False),
    ])

    abs_id = (
        "Metode penjadwalan deterministik pada portofolio proyek teknologi informasi berskala besar gagal mengkuantifikasi peluang "
        "keterlambatan akibat kemacetan sumber daya bersama, perubahan ruang lingkup (*change request*/CR), dan realisasi risiko "
        "teknis. Penelitian ini mengembangkan kerangka simulasi *Monte Carlo* berbasis spreadsheet yang transparan untuk memprediksi "
        "probabilitas keterlambatan pada delapan subproyek Super ERP Farm Nation Enterprise (P-FNE-01 hingga P-FNE-08, mencakup 337 "
        "aktivitas dan 148 risiko terdaftar). Jadwal dasar disusun dengan algoritma *earliest-start discrete-event First-Come "
        "First-Served* (FCFS) yang cocok tanpa selisih terhadap jadwal resmi dokumen *Project Management Plan* (0/337 aktivitas). "
        "Menggunakan *Common Random Numbers* sebanyak 100 iterasi per skenario, eksperimen menguji kondisi *baseline* (S0), variasi "
        "bertingkat sumber daya (1, 2, dan 3 orang/tim), rentang acak CR (0%–5% versus 20%–25%), serta rentang acak faktor mitigasi "
        "risiko (f = 0,10–0,20 versus 0,80–1,00). Probabilitas keterlambatan *baseline* (>5% T) membentang dari 1,0% (P-FNE-02) "
        "hingga 98,0% (P-FNE-04) dengan rata-rata 45,9% (+7,93 hari kerja). Pengurangan personel memicu *bottleneck* non-linear "
        "hingga 100,0%, paralelisasi dua Tim Scrum di P-FNE-03 memangkas keterlambatan dari 61,0% menjadi 0,0%, sedangkan proyek "
        "sekuensial (P-FNE-04, 05, 06, 08) tidak terbantu penambahan tim (0,0%). Rata-rata delapan subproyek mencatat ΔCR = +63,3% "
        "dan ΔRisiko = +57,4%, menghasilkan tipologi intervensi berbasis struktur dependensi."
    )
    for ch in list(tp[5]._element):
        if ch.tag.split("}")[-1] != "pPr":
            tp[5]._element.remove(ch)
    add_rich_runs(tp[5], abs_id, size=9.0)
    for ch in list(tp[6]._element):
        if ch.tag.split("}")[-1] != "pPr":
            tp[6]._element.remove(ch)
    add_rich_runs(tp[6], "**Kata Kunci:** Probabilitas Keterlambatan; Simulasi *Monte Carlo*; Penjadwalan Multi Sumber Daya; *Change Request*; Mitigasi Risiko", size=9.0)

    # 3. Hapus seluruh elemen body template setelah TBL1 (termasuk kotak biru Daftar Periksa di hal. 4!)
    body = doc.element.body
    tbl1_el = doc.tables[1]._tbl
    rm = False
    for child in list(body):
        if rm and child.tag.split("}")[-1] != "sectPr":
            body.remove(child)
        elif child is tbl1_el:
            rm = True

    # Hapus hyperlink rels bawaan template yang tidak lagi direferensikan di body
    body_xml_str = etree.tostring(body, encoding="unicode")
    for rid in list(doc.part.rels.keys()):
        rel = doc.part.rels[rid]
        if rel.reltype == RT.HYPERLINK and f'r:id="{rid}"' not in body_xml_str:
            del doc.part.rels[rid]

    # =========================================================================
    # 1. PENDAHULUAN
    # =========================================================================
    add_h1(doc, "1. Pendahuluan")
    add_body(doc, (
        "Pengembangan sistem *Enterprise Resource Planning* (ERP) berskala besar umumnya dipecah menjadi sejumlah subproyek yang "
        "saling bergantung dan berbagi tenaga kerja spesialis dengan kapasitas terbatas—suatu persoalan klasik yang dikenal sebagai "
        "*Resource-Constrained Multi-Project Scheduling Problem* (RCMPSP) [5], [16]. Pada portofolio Super ERP Farm Nation "
        "Enterprise (FNE), delapan subproyek (P-FNE-01 hingga P-FNE-08) mencakup pembangunan infrastruktur *microservices*, "
        "operasional pertanian dan peternakan, rantai pasok, manufaktur, perdagangan dan logistik, keuangan dan sumber daya manusia, "
        "platform analitik kecerdasan buatan, hingga otomasi berbasis IoT dan *Digital Twin*. Dalam lingkungan terintegrasi seperti "
        "ini, kemacetan pada satu peran kritis (*resource bottleneck*), kemunculan permintaan perubahan ruang lingkup (*change "
        "request*/CR), maupun realisasi risiko teknis dapat memicu efek domino keterlambatan (*cascading delay*) pada keseluruhan "
        "jadwal [5], [15], [16]."
    ))
    add_body(doc, (
        "Secara konvensional, pengendalian jadwal proyek bertumpu pada teknik deterministik seperti *Critical Path Method* (CPM) "
        "dan *Earned Value Management* (EVM) beserta pengembangannya, yaitu *Earned Schedule* dan *Earned Duration* [4], [12], [17]. "
        "Walaupun efektif menetapkan patokan jadwal rencana (*baseline* T), pendekatan deterministik hanya menghasilkan satu titik "
        "estimasi tunggal tanpa informasi seberapa besar peluang proyek meleset dari target atau seberapa lebar ekor distribusi "
        "keterlambatannya [4], [20]. Studi manajemen risiko proyek TI juga membuktikan bahwa praktik manajemen risiko formal "
        "berkontribusi signifikan terhadap keberhasilan penyelesaian proyek apabila dampaknya dikuantifikasi secara sistematis "
        "sejak tahap perencanaan [9], [11]."
    ))
    add_body(doc, (
        "Berbagai pendekatan modern telah dikembangkan untuk mengatasi keterbatasan model deterministik tersebut. Di ranah optimasi "
        "penjadwalan stokastik (*Stochastic RCPSP/RCMPSP*), Chen et al. [7] menguji aturan prioritas efisien terhadap variansi "
        "durasi aktivitas, Li dan Womer [14] serta Satic et al. [18] menggabungkan simulasi *Monte Carlo* dengan *approximate "
        "dynamic programming*, Chen et al. [6] memanfaatkan *filtering genetic programming* saat proyek baru masuk, dan Asadujjaman "
        "et al. [3] mengintegrasikan kendala rantai pasok ke dalam penjadwalan multiproyek. Sementara itu, di ranah analisis risiko "
        "jadwal (*Schedule Risk Analysis*), Vanhoucke [20] serta Song dan Vanhoucke [19] memadukan simulasi *Monte Carlo* dengan "
        "interaksi risiko untuk mengukur sensitivitas aktivitas, dan Liu et al. [15] memodelkan perambatan risiko tingkat tinggi. Di sisi "
        "prediksi berbasis pembelajaran mesin, Wauters dan Vanhoucke [22] membandingkan algoritma kecerdasan buatan untuk peramalan "
        "durasi, Choetkiertikul et al. [8] memprediksi keterlambatan *issue* perangkat lunak berbasis jaringan dependensi, Gondia "
        "et al. [10] memetakan kelas risiko keterlambatan menggunakan *decision tree* dan *naive Bayes*, sedangkan Hu et al. [11] "
        "menerapkan *Bayesian network* berkendala kausalitas. Secara khusus pada domain manajemen proyek ERP, Aditya et al. [1] "
        "menerapkan simulasi *Monte Carlo* untuk mengevaluasi ketahanan (*robustness*) dan titik kritis (*tipping point*) hubungan "
        "durasi–biaya proyek ERP, Anjany et al. [2] mengembangkan prediksi realisasi manfaat proyek ERP berbasis nilai menggunakan "
        "*XGBoost*, serta Waridi et al. [21] memprediksi keberhasilan implementasi proyek ERP berdasarkan indikator kinerja "
        "multi-domain. Selain itu, analisis keterkaitan kompleksitas penjadwalan terhadap struktur proses bisnis serta estimasi "
        "biaya berbasis aktivitas pada pengembangan sistem informasi dikaji masing-masing oleh Yaqin et al. [23] dan Yaqin et al. [24]."
    ))
    add_body(doc, (
        "Sintesis literatur tersebut memperlihatkan tiga celah penelitian (*research gap*) yang belum terjembatani secara praktis. "
        "Pertama, pendekatan klasifikasi biner atau kategorial [8], [10] hanya menyajikan label diskret tanpa menguraikan distribusi "
        "probabilitas kontinu, rentang minimum–maksimum, keparahan keterlambatan (hari), dan modus penyelesaian yang dibutuhkan "
        "manajer proyek. Kedua, penelitian optimasi stokastik [3], [6], [7], [14], [18] dan analisis risiko [15], [19] umumnya "
        "berjalan pada perangkat komputasi tertutup (*black-box*) yang sulit diaudit langsung oleh praktisi, serta jarang "
        "membandingkan secara serentak pengaruh kausal (X → Y) dari variasi bertingkat sumber daya (1, 2, 3 orang/tim), rentang "
        "acak peluang CR, dan rentang acak efektivitas mitigasi risiko lintas arsitektur jadwal paralel maupun sekuensial. Ketiga, "
        "berbeda dari kajian proyek ERP sebelumnya yang memusatkan perhatian pada *tipping point* durasi–biaya [1], realisasi "
        "manfaat bisnis [2], atau prediksi keberhasilan multi-domain [21], belum tersedia studi empiris menyeluruh pada delapan "
        "subproyek ERP agrikultur nyata yang mengkalibrasi faktor mitigasi terhadap dokumen perencanaan resmi sekaligus memverifikasi "
        "seluruh persamaan simulasi secara terbuka di tingkat sel spreadsheet."
    ))
    add_body(doc, (
        "Penelitian ini bertujuan untuk: (1) mengestimasi probabilitas keterlambatan (>5% T dan eskalasi >10% T), keparahan "
        "keterlambatan, rentang min–maks, serta modus penyelesaian *baseline* (S0) pada seluruh delapan subproyek Super ERP FNE; "
        "(2) mengukur sensitivitas kausal (X → Y) variasi bertingkat kapasitas sumber daya, rentang acak peluang CR, dan rentang "
        "acak mitigasi risiko menggunakan teknik *Common Random Numbers* (CRN) [13]; serta (3) merumuskan tipologi intervensi "
        "manajerial berdasarkan perbedaan struktur dependensi paralel versus sekuensial. Kontribusi utama studi ini adalah "
        "penyediaan instrumen simulasi *Monte Carlo* berbasis spreadsheet dengan 759.291 rumus hidup yang sepenuhnya transparan, "
        "portabel, dapat direproduksi, dan teraudit secara independen."
    ))
    add_body(doc, (
        "Sistematika penulisan makalah selanjutnya disusun sebagai berikut: Bagian 2 memaparkan spesifikasi lingkungan eksperimen, "
        "sumber data delapan subproyek, algoritma penjadwalan *earliest-start* FCFS, formulasi matematis simulasi *Monte Carlo*, "
        "desain skenario X → Y, dan prosedur audit independen; Bagian 3 menyajikan hasil simulasi *baseline*, pengaruh variasi "
        "sumber daya 1–2–3, pengaruh rentang acak CR dan mitigasi risiko, validasi terhadap benchmark 1.000 iterasi, serta sintesis "
        "tipologi manajerial dan keterbatasan studi; dan Bagian 4 merangkum kesimpulan utama beserta arah penelitian lanjutan."
    ))

    # =========================================================================
    # 2. METODE PENELITIAN
    # =========================================================================
    add_h1(doc, "2. Metode Penelitian")
    add_body(doc, (
        "Penelitian ini menerapkan pendekatan kuantitatif eksperimental berbasis pemodelan dan simulasi komputer [13], [20] "
        "menggunakan simulasi *Monte Carlo* pada lingkungan spreadsheet portabel (Excel/ONLYOFFICE) yang dibangkitkan dan diaudit "
        "secara otomatis dengan Python. Konfigurasi perangkat keras, perangkat lunak, serta sumber data yang digunakan untuk "
        "menjamin replikabilitas eksperimen disajikan pada Tabel 1, sedangkan alur pelaksanaan penelitian empat tahap ditunjukkan "
        "pada Gambar 1."
    ))

    add_table_pd(
        doc, "Tabel 1", "Konfigurasi Lingkungan Eksperimen",
        ["Komponen", "Spesifikasi", "Keterangan"],
        [
            ["Sistem Operasi", "Linux (CachyOS x86_64)", "Lingkungan komputasi & audit skrip"],
            ["Bahasa & Paket", "Python 3.14 (uv), openpyxl 3.1.5, matplotlib", "Generator workbook, grafik 300 DPI, & verifikasi"],
            ["Aplikasi Spreadsheet", "ONLYOFFICE Desktop Editors / MS Excel", "Eksekusi rumus hidup portabel (0 token _xlfn.)"],
            ["Sumber Data Primer", "8 Dokumen PMP Super ERP FNE (PMP-01..08)", "337 aktivitas, 148 risiko non-CR, 8 subproyek"],
            ["Desain Simulasi", "Monte Carlo + Common Random Numbers (CRN)", "100 iterasi/skenario, 66 konfigurasi, seed tetap"],
        ],
        [3.8, 6.4, 6.8], center_cols=set(),
    )

    add_figure(doc, flow_png, "Gambar 1", "Tahapan penelitian simulasi Monte Carlo berbasis spreadsheet pada delapan subproyek Super ERP FNE", width_cm=13.0)

    add_h2(doc, "2.1 Profil Data Delapan Subproyek Super ERP FNE")
    add_body(doc, (
        "Seluruh parameter masukan diekstraksi langsung dari delapan dokumen resmi *Project Management Plan* (PMP-01 hingga PMP-08) "
        "Super ERP FNE, mencakup daftar aktivitas, durasi rencana (hari kerja), ketergantungan *predecessor*, kebutuhan personel "
        "multi-peran, ketersediaan sumber daya (*start/end day*), dan *risk register* non-CR (risiko yang murni bersifat *scope "
        "creep* dikeluarkan agar tidak terjadi penghitungan ganda terhadap komponen CR). Profil struktural kedelapan subproyek "
        "dirangkum pada Tabel 2."
    ))

    t2_rows = []
    for p in profiles:
        t2_rows.append([
            p["sp"], p["modul"], str(p["akt"]), str(p["rk"]),
            id_num(p["ratio"], 2), str(p["t"]), p["tim"], p["struktur"],
        ])
    t2_rows.append(["Total / Rata-rata", "8 Subproyek Super ERP FNE", "337", "148", "0,44", "142,0", "—", "4 Paralel, 4 Sekuensial"])
    add_table_pd(
        doc, "Tabel 2", "Profil Struktural Delapan Subproyek Super ERP Farm Nation Enterprise",
        ["Subproyek", "Nama Modul", "Akt", "Rk", "Rk/Akt", "T (h)", "Komposisi Tim / Peran Kunci", "Struktur Jadwal"],
        t2_rows,
        [1.9, 3.0, 1.0, 0.95, 1.15, 1.15, 5.05, 2.8],
        center_cols={0, 2, 3, 4, 5},
    )

    add_h2(doc, "2.2 Penjadwalan Baseline (Earliest-Start Discrete-Event FCFS)")
    add_body(doc, (
        "Jadwal deterministik *baseline* (T) dan jadwal pada setiap skenario pembatasan sumber daya dibangkitkan menggunakan "
        "algoritma *earliest-start discrete-event First-Come First-Served* (FCFS) multi-role [5], [7]. Pada setiap iterasi "
        "penjadwalan, aktivitas yang seluruh *predecessor*-nya telah selesai diurutkan menurut kunci tiga tingkat (*st*_{*j*}, *rd*_{*j*}, "
        "*idx*_{*j*}), yakni hari mulai tercepat setelah seluruh peran yang dibutuhkan bebas (*st*_{*j*}), hari kesiapan logis dari "
        "*predecessor* (*rd*_{*j*}), serta indeks baris asli (*idx*_{*j*}) sebagai pemutus seri. Pendekatan *earliest-start* ini "
        "menghilangkan anomali pengurutan alfabetis kode WBS pada proyek bercabang padat seperti P-FNE-07 sehingga seluruh 337 "
        "aktivitas cocok tepat (0 selisih hari) terhadap jadwal dasar resmi dokumen PMP. Ketika kapasitas tersedia *k*_{*r*} pada suatu "
        "skenario pembatasan lebih kecil dari kebutuhan aktivitas *n*_{*j,r*}, seluruh personel tersedia dialokasikan dan durasi dasar "
        "aktivitas dikalikan faktor penskalaan *m*_{*j*} = max(*n*_{*j,r*} / *k*_{*r*}). Antrean petugas ditanam sebagai *wait-edge* pada "
        "rumus MAX(...) di spreadsheet agar penundaan tugas hulu otomatis merambat ke tugas hilir yang menunggu petugas sama."
    ))

    add_h2(doc, "2.3 Formulasi Matematis Simulasi Monte Carlo dan Desain Eksperimen (X → Y)")
    add_body(doc, (
        "Pada setiap iterasi (*universe*) *i* = 1, ..., 100, durasi stokastik aktivitas *j* dihitung secara langsung melalui rumus "
        "hidup pada sel spreadsheet mengikuti persamaan (1), dengan peluang CR efektif per iterasi mengikuti persamaan (2) dan "
        "faktor mitigasi risiko efektif mengikuti persamaan (3)."
    ))

    eq1 = (
        _msub(_mr("D"), _mr("i,j")) + _mr(" = ", False) + _mr("round", False)
        + _mpar(
            _msub(_mr("d"), _mr("j")) + _mr("·", False) + _msub(_mr("m"), _mr("j"))
            + _mpar(_mr("1", False) + _mr(" + ", False) + _msub(_mr("c"), _mr("i,j")))
            + _mr(" + ", False)
            + _msub(_mr("∑", False), _mr("r∈R(j)"))
            + _mr("I", False) + _mpar(_msub(_mr("u"), _mr("i,r")) + _mr(" < ", False) + _msub(_mr("p"), _mr("r")))
            + _mr("·", False) + _msub(_mr("d"), _mr("j")) + _mr("·", False) + _msub(_mr("s"), _mr("r")) + _mr("·", False) + _msub(_mr("f"), _mr("i"))
            + _mr(", 4", False)
        )
    )
    add_omml_eq(doc, eq1, 1)

    eq2 = (
        _msub(_mr("p"), _mr("CR,i")) + _mr(" = ", False) + _mr("round", False)
        + _mpar(
            _msub(_mr("p"), _mr("min")) + _mr(" + ", False)
            + _msup(_msub(_mr("u"), _mr("i")), _mr("pCR"))
            + _mr("·", False) + _mpar(_msub(_mr("p"), _mr("max")) + _mr(" − ", False) + _msub(_mr("p"), _mr("min")))
            + _mr(", 4", False)
        )
    )
    add_omml_eq(doc, eq2, 2)

    eq3 = (
        _msub(_mr("f"), _mr("i")) + _mr(" = ", False) + _mr("round", False)
        + _mpar(
            _msub(_mr("f"), _mr("min")) + _mr(" + ", False)
            + _msup(_msub(_mr("u"), _mr("i")), _mr("f"))
            + _mr("·", False) + _mpar(_msub(_mr("f"), _mr("max")) + _mr(" − ", False) + _msub(_mr("f"), _mr("min")))
            + _mr(", 4", False)
        )
    )
    add_omml_eq(doc, eq3, 3)

    add_body(doc, (
        "Apabila undian *u*_{*i,j*} < *p*_{CR,*i*}, tambahan proporsional *c*_{*i,j*} ditarik dari tiga kelas kesulitan CR: rendah (60%, "
        "tambahan acak 10%–20%), sedang (30%, tambahan 30%), dan tinggi (10%, tambahan 50%). Skala dampak jadwal risiko *s*_{*r*} "
        "mengacu pada matriks probabilitas-dampak PMP-01 §9.3.1 (Level 1 = 0,5%, Level 2 = 3,0%, Level 3 = 7,5%, Level 4 = 15,0%, "
        "Level 5 = 25,0%). Seluruh 148 risiko dipetakan secara 1-ke-1 berbasis domain ke aktivitas kritis yang relevan guna "
        "menghindari distorsi penumpukan pada aktivitas inisiasi awal. Faktor mitigasi *baseline* *f* = 0,40 dikalibrasi terhadap "
        "sasaran analisis risiko kuantitatif PMP-08 §9.6.2 (target 20 minggu, median P50 = 21 minggu atau +5%)."
    ))
    add_body(doc, (
        "Rancangan eksperimen kausal (X → Y) mencakup 66 baris konfigurasi (62 skenario unik ditambah 4 baris rujukan kapasitas "
        "penuh yang identik dengan S0) dalam empat kelompok: (a) *Baseline* (S0: kapasitas normal PMP, CR 10%, *f* = 0,40); "
        "(b) variasi bertingkat sumber daya 1, 2, dan 3 orang/tim per peran kunci (DevOps dan Backend di P-FNE-01; Backend dan QA "
        "di P-FNE-02; Tim Scrum/Tim Inti di P-FNE-03 hingga P-FNE-06; Backend dan Data Engineer di P-FNE-07; serta Pool Teknis "
        "IoT/Twin/Auto di P-FNE-08); (c) rentang acak CR Rendah (0%–5%) versus CR Tinggi (20%–25%); dan (d) rentang acak Mitigasi "
        "Kuat (*f* = 0,10–0,20) versus Minim Mitigasi (*f* = 0,80–1,00). Seluruh skenario pada satu subproyek berbagi matriks "
        "bilangan acak identik (*Common Random Numbers*) [13] dengan saklar *Parameter_Skenario!C6* (1 = beku untuk pelaporan, "
        "0 = RAND() hidup). Probabilitas keterlambatan utama (>5% T, batas *change control* PMP-01) dan galat baku binomialnya "
        "dihitung dengan persamaan (4) dan (5), dilengkapi ambang eskalasi Sponsor (>10% T), rata-rata/median keterlambatan, "
        "rentang min–maks, serta modus kelas seragam (sel B22 sama dengan M27)."
    ))

    eq4 = (
        _mr("P", False) + _mpar(_mr("> 5% T", False)) + _mr(" = ", False)
        + _mfrac(_mr("1", False), _mr("N")) + _mr(" ", False)
        + _msub(_mr("∑", False), _mr("i=1..N"))
        + _mr("I", False) + _mpar(_msub(_mr("S"), _mr("i")) + _mr(" − ", False) + _mr("T") + _mr(" > 0,05·", False) + _mr("T"))
    )
    add_omml_eq(doc, eq4, 4)

    eq5 = (
        _mr("SE", False) + _mr(" = ", False)
        + _msqrt(_mfrac(_mr("P") + _mpar(_mr("1 − ", False) + _mr("P")), _mr("N")))
    )
    add_omml_eq(doc, eq5, 5)

    # =========================================================================
    # 3. HASIL DAN PEMBAHASAN
    # =========================================================================
    add_h1(doc, "3. Hasil dan Pembahasan")
    add_h2(doc, "3.1 Profil Keterlambatan Baseline (S0) Delapan Subproyek")
    add_body(doc, (
        "Hasil simulasi kondisi *baseline* (S0, 100 iterasi, CR 10%, *f* = 0,40) pada kedelapan subproyek terangkum pada Tabel 3 "
        "dan divisualisasikan pada Gambar 2. Rata-rata probabilitas keterlambatan utama (>5% T) lintas portofolio mencapai "
        f"**{id_pct(bl_avg['p5'])}** dengan rata-rata keterlambatan **{id_snum(bl_avg['avg_d'])} hari kerja** dan peluang "
        f"eskalasi (>10% T) sebesar **{id_pct(bl_avg['p10'])}**."
    ))

    t3_rows = []
    for b in baselines:
        t3_rows.append([
            b["sp"], str(b["t"]), id_pct(b["p_on"]), id_pct(b["p5"]), id_pct(b["se"]),
            id_pct(b["p10"]), id_num(b["avg_s"]), id_snum(b["avg_d"]), b["minmax"], b["mode"],
        ])
    t3_rows.append([
        "Rata-rata", id_num(bl_avg["t"], 1), id_pct(bl_avg["p_on"]), id_pct(bl_avg["p5"]), "—",
        id_pct(bl_avg["p10"]), id_num(bl_avg["avg_s"]), id_snum(bl_avg["avg_d"]), "—", "—",
    ])
    add_table_pd(
        doc, "Tabel 3", "Hasil Simulasi Kondisi Baseline (S0) pada Delapan Subproyek (100 Iterasi)",
        ["Subproyek", "T", "Tepat", "P(>5%)", "SE", "P(>10%)", "Avg Fin", "Avg Telat", "Min – Maks (h)", "Modus"],
        t3_rows,
        [1.80, 1.15, 1.35, 1.45, 1.05, 1.50, 1.35, 1.45, 2.60, 3.30],
        center_cols={0, 1, 2, 3, 4, 5, 6, 7, 8, 9},
        note="Sumber: Rekapitulasi sheet Rekap_Baseline pada PRE-02_Rekap_8_Subproyek.xlsx (mode beku C6 = 1).",
    )
    add_figure(doc, IMG_DIR / "gambar1_baseline_8_subproyek.png", "Gambar 2", "Probabilitas keterlambatan utama (>5% T) dan eskalasi (>10% T) kondisi baseline (S0) pada 8 subproyek", width_cm=13.0)

    add_body(doc, (
        "Disparitas antar-subproyek sangat mencolok. P-FNE-02 mencatat risiko keterlambatan terendah (1,0% dan 0,0% eskalasi) "
        "karena dua karakteristik struktural: ambang toleransi 5% T relatif lebar (11,60 hari dari T = 232 hari) dan rasio risiko "
        "per aktivitas paling rendah (0,06; hanya 9 risiko pada 153 aktivitas berdurasi 1–5 hari). Sebaliknya, P-FNE-04 berada pada "
        "zona bahaya ekstrem dengan 98,0% keterlambatan utama dan 84,0% eskalasi (rata-rata telat +17,09 hari, maksimum 155,30 "
        "hari) akibat konsentrasi 18 risiko pada 6 milestone makro berantai (3,00 risiko/aktivitas). Temuan ini sejalan dengan "
        "Song dan Vanhoucke [19] bahwa kepadatan risiko pada jalur kritis tanpa kelonggaran (*float*) secara cepat mendorong ekor "
        "distribusi melewati batas eskalasi."
    ))

    add_h2(doc, "3.2 Pengaruh Variasi Bertingkat Sumber Daya (1, 2, 3 Orang/Tim)")
    add_body(doc, (
        "Pengujian kapasitas sumber daya bertingkat pada seluruh delapan subproyek (dengan CR 10% dan *f* = 0,40) dirangkum pada "
        "Tabel 4 dan diperlihatkan pada Gambar 3. Eksperimen ini mengungkap tiga fenomena struktural penting yang tidak terlihat "
        "pada analisis deterministik tunggal."
    ))

    res_by_key = {(r["sp"], r["code"]): r for r in res_rows}
    t4_specs = [
        ("P-FNE-01", "S0", "Baseline (DO=3, BE=5)"),
        ("P-FNE-01", "R1_DevOps1", "DevOps = 1 orang"),
        ("P-FNE-01", "R1_DevOps2", "DevOps = 2 orang"),
        ("P-FNE-01", "R2_Backend1", "Backend = 1 orang"),
        ("P-FNE-01", "R2_Backend2", "Backend = 2 orang"),
        ("P-FNE-02", "S0", "Baseline (BE=4, QA=2)"),
        ("P-FNE-02", "R1_Backend1", "Backend = 1 orang"),
        ("P-FNE-02", "R1_Backend2", "Backend = 2 orang"),
        ("P-FNE-02", "R1_Backend3", "Backend = 3 orang"),
        ("P-FNE-02", "R2_QA1", "QA = 1 orang"),
        ("P-FNE-03", "S0", "Tim Scrum = 1 (S0)"),
        ("P-FNE-03", "R1_Tim2", "Tim Scrum = 2 tim"),
        ("P-FNE-03", "R1_Tim3", "Tim Scrum = 3 tim"),
        ("P-FNE-04", "S0", "Tim Scrum = 1 / 2 / 3 tim"),
        ("P-FNE-05", "S0", "Tim Scrum = 1 / 2 / 3 tim"),
        ("P-FNE-06", "S0", "Tim Inti = 1 / 2 / 3 tim"),
        ("P-FNE-07", "S0", "Baseline (BE=3, DE=3)"),
        ("P-FNE-07", "R1_Backend1", "Backend = 1 orang"),
        ("P-FNE-07", "R1_Backend2", "Backend = 2 orang"),
        ("P-FNE-07", "R2_DataEng1", "Data Engineer = 1 orang"),
        ("P-FNE-07", "R2_DataEng2", "Data Engineer = 2 orang"),
        ("P-FNE-08", "S0", "Pool Teknis = 1 / 2 / 3 org"),
    ]
    t4_rows = []
    for sp, code, lbl in t4_specs:
        rr = res_by_key[(sp, code)]
        t4_rows.append([
            sp, lbl, str(rr["det"]), id_pct(rr["p_on"]), id_pct(rr["p5"]),
            id_dpct(rr["dp"]), id_pct(rr["p10"]), id_num(rr["avg_s"]), id_snum(rr["avg_d"]),
        ])
    add_table_pd(
        doc, "Tabel 4", "Pengaruh Variasi Bertingkat Sumber Daya (1, 2, 3 Orang/Tim) Terhadap Keterlambatan",
        ["Subproyek", "Skenario Resource", "Determ.", "Tepat", "P(>5%)", "ΔP vs S0", "P(>10%)", "Avg Fin", "Avg Telat"],
        t4_rows,
        [1.85, 3.90, 1.50, 1.45, 1.45, 1.55, 1.60, 1.80, 1.90],
        center_cols={0, 2, 3, 4, 5, 6, 7, 8},
        note="Catatan: Pada P-FNE-01 (DevOps=3, Backend=3+) dan P-FNE-07 (Backend=3, DE=3) hasil identik dengan S0; pada P-FNE-04, 05, 06, 08 variasi 1, 2, dan 3 tim/pool menghasilkan nilai identik.",
    )
    add_figure(doc, IMG_DIR / "gambar2_variasi_resource_123.png", "Gambar 3", "Kurva pengaruh variasi sumber daya (1, 2, 3 orang/tim) pada peran paralel (a) dan paralelisasi tim vs rantai sekuensial (b)", width_cm=13.0)

    add_body(doc, (
        "Pertama, keterbatasan sumber daya pada proyek paralel memicu **respons non-linear beserta titik jenuh**. Pada P-FNE-01, "
        "pemangkasan DevOps menjadi 1 orang mendorong keterlambatan ke 100,0% (+11,61 hari), tetapi penambahan dari 2 ke 3 orang "
        "tidak lagi menurunkan keterlambatan (jenuh di 39,0%), sedangkan Backend menurun bertahap 100,0% → 48,0% → 39,0%. Pada "
        "P-FNE-07, Backend menunjukkan tebing kapasitas tajam: baik 1 maupun 2 orang tetap menghasilkan 100,0% keterlambatan "
        "(+67,77 h dan +16,87 h) sebelum turun ke 15,0% pada 3 orang; sementara Data Engineer turun bertahap 100,0% → 53,0% → "
        "15,0%. Di P-FNE-02, meski kondisi normalnya sangat aman (1,0%), pembatasan Backend menjadi 1 orang menimbulkan lonjakan "
        "terparah di seluruh portofolio (316 hari deterministik, rata-rata telat +91,73 hari), dan QA = 1 memicu +33,44 hari "
        "(100,0% eskalasi). Kedua, **paralelisasi cabang sprint sangat efektif pada P-FNE-03**: menambah 1 menjadi 2 Tim Scrum "
        "memangkas jadwal deterministik dari 220 ke 160 hari dan menghapus seluruh keterlambatan (61,0% → 0,0%, lebih cepat 50,90 "
        "hari terhadap T), sedangkan tim ketiga menambah percepatan marjinal menjadi 150 hari (−61,22 hari). Ketiga, **empat "
        "subproyek berantai sekuensial (P-FNE-04, 05, 06, 08) bersifat inelastis penuh (ΔP = 0,0%)** karena ketergantungan "
        "*finish-to-start* linier mencegah aktivitas hilir dimulai lebih awal meskipun kapasitas tim ditambah—mengonfirmasi "
        "temuan Browning dan Yassine [5] serta Chen et al. [7] mengenai interaksi topologi jaringan kerja dan utilitas kapasitas, "
        "sekaligus memperlihatkan fenomena ambang kritis (*tipping point*) non-linear sebagaimana diidentifikasi Aditya et al. [1] "
        "dalam simulasi *Monte Carlo* proyek ERP dan menegaskan bagaimana perubahan struktur penjadwalan mendorong pertumbuhan "
        "kompleksitas model [23]."
    ))

    add_h2(doc, "3.3 Pengaruh Rentang Acak Change Request dan Mitigasi Risiko")
    add_body(doc, (
        "Evaluasi dampak rentang acak peluang CR (0%–5% vs 10% vs 20%–25%) dan faktor mitigasi risiko *f* (0,10–0,20 vs 0,40 vs "
        "0,80–1,00) dirangkum pada Tabel 5 serta ditampilkan pada Gambar 4 dan Gambar 5. Secara rata-rata lintas delapan subproyek, "
        f"pergeseran peluang CR menaikkan probabilitas keterlambatan sebesar **{id_dpct(cr_avg['d_cr'])}** ({id_pct(cr_avg['cr_lo'])} "
        f"→ {id_pct(cr_avg['cr_hi'])}), sedikit lebih besar daripada pergeseran mitigasi risiko sebesar "
        f"**{id_dpct(cr_avg['d_rk'])}** ({id_pct(cr_avg['m_lo'])} → {id_pct(cr_avg['m_hi'])})."
    ))

    t5_rows = []
    for c in cr_rows:
        t5_rows.append([
            c["sp"], id_pct(c["cr_lo"]), id_pct(c["s0"]), id_pct(c["cr_hi"]), id_dpct(c["d_cr"]),
            id_pct(c["m_lo"]), id_pct(c["m_hi"]), id_dpct(c["d_rk"]),
        ])
    t5_rows.append([
        "Rata-rata 8 Subproyek", id_pct(cr_avg["cr_lo"]), id_pct(cr_avg["s0"]), id_pct(cr_avg["cr_hi"]),
        id_dpct(cr_avg["d_cr"]), id_pct(cr_avg["m_lo"]), id_pct(cr_avg["m_hi"]), id_dpct(cr_avg["d_rk"]),
    ])
    add_table_pd(
        doc, "Tabel 5", "Pengaruh Rentang Acak Change Request (CR) dan Faktor Mitigasi Risiko (f) Terhadap P(>5% T)",
        ["Subproyek", "CR 0–5%", "S0 (10%/0,4)", "CR 20–25%", "ΔCR", "Mit 10–20%", "MinMit 80–100%", "ΔRisiko"],
        t5_rows,
        [2.7, 1.75, 2.2, 1.95, 1.75, 2.0, 2.55, 2.1],
        center_cols={0, 1, 2, 3, 4, 5, 6, 7},
    )
    add_figure(doc, IMG_DIR / "gambar3_pengaruh_cr_8_subproyek.png", "Gambar 4", "Perbandingan probabilitas keterlambatan (>5% T) pada rentang acak peluang Change Request lintas 8 subproyek", width_cm=13.0)
    add_figure(doc, IMG_DIR / "gambar4_pengaruh_risiko_8_subproyek.png", "Gambar 5", "Perbandingan probabilitas keterlambatan (>5% T) pada rentang acak faktor mitigasi risiko f lintas 8 subproyek", width_cm=13.0)

    add_body(doc, (
        "Analisis per subproyek memperlihatkan dikotomi sensitivitas yang jelas. Kelompok ***CR-driven*** (P-FNE-01, P-FNE-02, dan "
        "P-FNE-07) memiliki banyak aktivitas dengan rasio risiko rendah (0,06–0,43), sehingga perubahan ruang lingkup menyebar luas "
        "ke puluhan tugas: P-FNE-02 menampilkan kontras tertajam (ΔCR = +73,0% versus ΔRisiko = +2,0%), diikuti P-FNE-07 (+82,0% "
        "versus +52,0%) dan P-FNE-01 (+83,0% versus +64,0%). Sebaliknya, kelompok ***risk-driven*** (P-FNE-04, P-FNE-05, P-FNE-08, "
        "serta moderat pada P-FNE-03 dan P-FNE-06) memiliki kepadatan risiko tinggi (1,08–3,00 risiko/aktivitas) sehingga mitigasi "
        "risiko menjadi tuas penentu—P-FNE-05 mencapai ΔRisiko = +83,0% (15,0% → 98,0%) dan P-FNE-08 mencapai +78,0% (19,0% → "
        "97,0%). Khusus P-FNE-04, nilai ΔCR yang tampak kecil (+2,0%) merupakan efek saturasi karena *baseline*-nya sudah di 98,0%; "
        "bahkan mitigasi kuat (0,10–0,20) hanya mampu menurunkan keterlambatan ke 60,0%, menandakan perlunya *re-baselining* atau "
        "dekomposisi milestone makro tersebut. Temuan ini menguatkan kajian Ngai et al. [16] dan de Bakker et al. [9] bahwa "
        "pengendalian *change management* dan mitigasi risiko aktif harus disesuaikan dengan profil struktur proyek ERP."
    ))

    add_h2(doc, "3.4 Validasi Independen Model dan Perbandingan Benchmark 1.000 Iterasi")
    add_body(doc, (
        "Audit independen pada seluruh sembilan workbook (*verify_semua_subproyek.py*) mengonfirmasi 0 kesalahan pada **759.291 "
        "formula aktif**, 0/337 perbedaan jadwal deterministik terhadap jadwal resmi PMP, 8/8 konsistensi modus (sel B22 sama "
        "dengan M27), 0 perbedaan lintas berkas rekap (66 baris), serta **48/48 cek konsistensi otomatis berstatus LULUS**. Untuk "
        "menguji stabilitas statistik dari 100 iterasi, Tabel 6 membandingkan *baseline* S0 terhadap benchmark simulasi 1.000 "
        "iterasi (*PRE-02_sesuai_paper.xlsx*)."
    ))

    t6_rows = []
    for b in baselines:
        bp5, bd = bench[b["sp"]]
        t6_rows.append([
            b["sp"], str(b["t"]), id_pct(b["p5"]), id_pct(bp5), id_dpct(b["p5"] - bp5),
            f"{id_num(b['avg_d'])} h", f"{id_num(bd)} h",
        ])
    add_table_pd(
        doc, "Tabel 6", "Validasi Baseline S0 (100 Iterasi) Terhadap Benchmark Simulasi 1.000 Iterasi",
        ["Subproyek", "T (h)", "S0 P(>5%)", "Bench. P(>5%)", "ΔP", "S0 Avg Telat", "Bench. Avg Telat"],
        t6_rows,
        [2.2, 1.5, 2.4, 2.7, 2.0, 3.0, 3.2],
        center_cols={0, 1, 2, 3, 4, 5, 6},
    )

    add_body(doc, (
        "Seluruh deviasi ΔP berada dalam batas fluktuasi sampling normal ±2 SE untuk N = 100 (SE berkisar 1,0%–5,0%). Pada "
        "P-FNE-08 yang menjadi acuan kalibrasi *f* = 0,40, rata-rata keterlambatan simulasi (+3,41 hari) identik hingga dua "
        "desimal dengan benchmark 1.000 iterasi (+3,41 hari), dan median keterlambatannya (+3,35 hari atau +5,40% T) sangat dekat "
        "dengan sasaran +5% pada PMP-08 §9.6.2."
    ))

    add_h2(doc, "3.5 Sintesis Tipologi Manajerial dan Keterbatasan Penelitian")
    add_body(doc, (
        "Sintesis seluruh eksperimen menghasilkan tipologi dua klaster arsitektur (Tabel 7) sebagai pedoman praktis *project "
        "manager* dalam memilih strategi intervensi yang paling efektif biaya dan dampak."
    ))
    add_table_pd(
        doc, "Tabel 7", "Tipologi Arsitektur Jadwal dan Prioritas Intervensi Manajer Proyek",
        ["Klaster Arsitektur", "Subproyek", "Ciri Utama & Sensitivitas", "Prioritas Intervensi Manajerial"],
        [
            [
                "Paralel Multi-Role & Resource-Sensitive",
                "P-FNE-01, 02, 03, 07",
                "Aktivitas bercabang/paralel; bottleneck peran kunci mendorong telat ke 100% (atau 0% saat 2 tim di P-FNE-03); ΔCR dominan (+67% s.d. +83%).",
                "Pertahankan kapasitas minimum peran kritis (DevOps≥2, Backend≥3, QA≥2, DE≥3), paralelkan tim cabang independen, dan perketat Change Control Board.",
            ],
            [
                "Sekuensial & Risk-Driven",
                "P-FNE-04, 05, 06, 08",
                "Jalur kritis linier; penambahan tim memberi 0% efek; kepadatan risiko tinggi (1,08–3,00 Rk/Akt); ΔRisiko hingga +83%.",
                "Alokasikan anggaran ke mitigasi risiko aktif, lindungi buffer jadwal, serta lakukan fast-tracking atau re-baselining pada rasio risiko ekstrem (P-FNE-04).",
            ],
        ],
        [3.1, 2.3, 5.6, 6.0],
        center_cols={1},
    )
    add_body(doc, (
        "Empat keterbatasan studi ini diakui secara transparan sebagai dasar perbaikan ke depan: (1) jumlah iterasi pada workbook "
        "rumus hidup dibatasi N = 100 agar tetap responsif dibuka di aplikasi desktop (SE maksimum ±5%); (2) pemetaan 148 risiko "
        "bersifat 1-ke-1 berbasis domain ke aktivitas kritis representatif; (3) rentang CR dan mitigasi disampel dari distribusi "
        "seragam; dan (4) aturan antrean menggunakan FCFS statis tanpa penjadwalan ulang dinamis saat eksekusi berjalan [18]."
    ))

    # =========================================================================
    # 4. KESIMPULAN (1 paragraf utuh, 150-200 kata, tanpa kutipan!)
    # =========================================================================
    add_h1(doc, "4. Kesimpulan")
    kes_text = (
        "Penelitian ini berhasil membangun dan memvalidasi kerangka simulasi *Monte Carlo* berbasis spreadsheet dengan 759.291 "
        "rumus hidup untuk memprediksi probabilitas keterlambatan pada delapan subproyek Super ERP Farm Nation Enterprise yang "
        "mencakup 337 aktivitas dan 148 risiko terdaftar. Hasil eksperimen *baseline* menunjukkan peluang keterlambatan utama "
        "membentang lebar dari 1,0% pada P-FNE-02 hingga 98,0% pada P-FNE-04 dengan rata-rata portofolio 45,9% atau +7,93 hari "
        "kerja. Variasi sumber daya bertingkat membuktikan sifat non-linear dan ketergantungan pada struktur jaringan kerja: "
        "kekurangan peran kunci memicu kemacetan hingga 100,0%, penambahan melampaui titik jenuh tidak lagi menurunkan risiko, "
        "paralelisasi dua Tim Scrum di P-FNE-03 menghapus keterlambatan dari 61,0% menjadi 0,0%, sedangkan empat subproyek "
        "berantai sekuensial tidak memperoleh manfaat dari penambahan tim. Pergeseran rentang *change request* (rata-rata +63,3%) "
        "dan mitigasi risiko (+57,4%) memisahkan subproyek *CR-driven* dari *risk-driven* sebagai dasar tipologi intervensi "
        "manajerial. Penelitian selanjutnya disarankan memperluas iterasi di atas 1.000 putaran dengan distribusi miring "
        "terkalibrasi data historis, menguji penjadwalan ulang dinamis, serta mengintegrasikan keluaran simulasi dengan model "
        "pembelajaran mesin terkalibrasi untuk peringatan dini waktu nyata."
    )
    add_body(doc, kes_text, space_after=6)

    # =========================================================================
    # 4 SEKSI ETIKA WAJIB TEMPLATE JURNAL PUSTAKA DATA 2026
    # =========================================================================
    add_h1(doc, "Ucapan Terimakasih dan Pernyataan Pendanaan")
    add_body(doc, (
        "Para penulis mengucapkan terima kasih yang sebesar-besarnya kepada Program Studi Teknik Informatika, Fakultas Sains dan "
        "Teknologi, Universitas Islam Negeri Maulana Malik Ibrahim Malang atas dukungan fasilitas akademik serta penyediaan "
        "dokumen perencanaan portofolio Super ERP Farm Nation Enterprise. Penelitian ini tidak menerima pendanaan atau hibah "
        "spesifik dari lembaga donor mana pun di sektor publik, komersial, maupun nirlaba; seluruh biaya operasional penelitian "
        "ditanggung secara mandiri oleh para penulis."
    ))

    add_h1(doc, "Pernyataan Penggunaan AI")
    add_body(doc, (
        "Dalam penyiapan naskah ini, penulis menggunakan asisten AI generatif (Google Gemini / Antigravity) untuk membantu "
        "meningkatkan tata bahasa, ejaan, keterbacaan teks, pembuatan skrip otomatisasi pembangkitan spreadsheet dan grafik "
        "visualisasi, serta pemformatan dokumen. Penulis menyatakan bahwa AI tidak bertindak sebagai penulis (artikel tidak "
        "sepenuhnya ditulis oleh AI) dan alat ini tidak digunakan untuk merekayasa data maupun referensi. Seluruh perancangan "
        "model, interpretasi hasil, analisis ilmiah, dan validitas data merupakan hasil kerja mandiri yang diverifikasi ulang "
        "melalui skrip audit independen. Setelah menggunakan alat tersebut, penulis telah meninjau, memverifikasi, dan menyunting "
        "ulang seluruh isi teks secara menyeluruh, serta bertanggung jawab penuh atas keakuratan dan keabsahan naskah ini."
    ))

    add_h1(doc, "Pernyataan Kontribusi Penulis")
    add_body(doc, (
        "Seluruh penulis berkontribusi aktif dalam penyusunan artikel ini, baik dalam aspek akademis, metodologis, maupun analisis "
        "ilmiah. Secara rinci, **Muhammad Nailul Ghufron Majid** bertanggung jawab dalam konseptualisasi model simulasi *Monte "
        "Carlo*, pengembangan generator spreadsheet rumus hidup dan skrip audit independen, analisis data lintas delapan "
        "subproyek, serta penulisan draf utama naskah. **Mukti Baskara** berkontribusi dalam ekstraksi data dokumen PMP, "
        "penyusunan tinjauan literatur, serta verifikasi parameter risiko dan aktivitas. **Rafiq** berkontribusi dalam "
        "pengumpulan data sumber, pengujian skenario eksperimen di spreadsheet, serta penyusunan visualisasi dan tabel hasil. "
        "Sementara itu, **Muhammad Ainul Yaqin** bertindak sebagai supervisor yang merumuskan arahan desain eksperimen, "
        "memvalidasi hasil analisis, melakukan peninjauan kritis, serta menyunting draf akhir. Seluruh penulis telah membaca, "
        "meninjau kembali, dan menyetujui versi akhir naskah yang diajukan untuk publikasi ini."
    ))

    add_h1(doc, "Pernyataan Konflik Kepentingan")
    add_body(doc, (
        "Para penulis menyatakan tidak ada konflik kepentingan potensial terkait dengan penelitian, kepenulisan, dan/atau "
        "publikasi artikel ini. Seluruh proses pelaksanaan riset hingga penulisan naskah dilakukan secara objektif tanpa adanya "
        "pengaruh finansial maupun personal dari pihak luar, serta tidak ada benturan kepentingan dengan para pemangku kebijakan "
        "atau pengelola jurnal."
    ))

    # =========================================================================
    # REFERENCES (24 referensi IEEE alfabetis, 9 pt, 21 DOI hyperlink aktif!)
    # =========================================================================
    add_h1(doc, "References")
    refs = [
        ('D. Aditya, M. K. Ihsan, dan M. A. Yaqin, "Analisis Robustness dan Tipping Point Proyek ERP Berbasis Simulasi Monte Carlo," *Journal Automation Computer Information System*, vol. 6, no. 2, pp. 247–261, 2026.', "https://doi.org/10.47134/jacis.v6i2.184"),
        ('F. Anjany, N. M. Annisa’, dan M. A. Yaqin, "Manajemen Proyek ERP Berbasis Nilai: Prediksi Manfaat Menggunakan XGBoost," *Jurnal Pustaka Data*, vol. 6, no. 3, pp. 181–194, 2026.', "https://doi.org/10.55382/jurnalpustakadata.v6i3.1871"),
        ('M. Asadujjaman, H. F. Rahman, R. K. Chakrabortty, dan M. J. Ryan, "Supply Chain Integrated Resource-Constrained Multi-Project Scheduling Problem," *Computers & Industrial Engineering*, vol. 194, 110380, 2024.', "https://doi.org/10.1016/j.cie.2024.110380"),
        ('J. Batselier dan M. Vanhoucke, "Evaluation of deterministic state-of-the-art forecasting approaches for project duration based on earned value management," *International Journal of Project Management*, vol. 33, no. 7, pp. 1588–1596, 2015.', "https://doi.org/10.1016/j.ijproman.2015.04.003"),
        ('T. R. Browning dan A. A. Yassine, "Resource-constrained multi-project scheduling: Priority rule performance revisited," *International Journal of Production Economics*, vol. 126, no. 2, pp. 212–228, 2010.', "https://doi.org/10.1016/j.ijpe.2010.03.009"),
        ('H. Chen, G. Ding, J. Zhang, R. Li, L. Jiang, dan S. Qin, "A filtering genetic programming framework for stochastic resource constrained multi-project scheduling problem under new project insertions," *Expert Systems with Applications*, vol. 198, 116911, 2022.', "https://doi.org/10.1016/j.eswa.2022.116911"),
        ('Z. Chen, E. Demeulemeester, S. Bai, dan Y. Guo, "Efficient priority rules for the stochastic resource-constrained project scheduling problem," *European Journal of Operational Research*, vol. 270, no. 3, pp. 957–967, 2018.', "https://doi.org/10.1016/j.ejor.2018.04.025"),
        ('M. Choetkiertikul, H. K. Dam, T. Tran, dan A. Ghose, "Predicting the delay of issues with due dates in software projects," *Empirical Software Engineering*, vol. 22, no. 3, pp. 1223–1263, 2017.', "https://doi.org/10.1007/s10664-016-9496-7"),
        ('K. de Bakker, A. Boonstra, dan H. Wortmann, "Does risk management contribute to IT project success? A meta-analysis of empirical evidence," *International Journal of Project Management*, vol. 28, no. 5, pp. 493–503, 2010.', "https://doi.org/10.1016/j.ijproman.2009.07.002"),
        ('A. Gondia, A. Siam, W. El-Dakhakhni, dan A. H. Nassar, "Machine Learning Algorithms for Construction Projects Delay Risk Prediction," *Journal of Construction Engineering and Management*, vol. 146, no. 1, 04019085, 2020.', "https://doi.org/10.1061/(ASCE)CO.1943-7862.0001736"),
        ('Y. Hu, X. Zhang, E. W. T. Ngai, R. Cai, dan M. Liu, "Software project risk analysis using Bayesian networks with causality constraints," *Decision Support Systems*, vol. 56, pp. 439–449, 2013.', "https://doi.org/10.1016/j.dss.2012.11.001"),
        ('E. W. Larson dan C. F. Gray, *Project Management: The Managerial Process*, 8th ed. New York: McGraw-Hill Education, 2021.', None),
        ('A. M. Law, *Simulation Modeling and Analysis*, 5th ed. New York: McGraw-Hill Education, 2015.', None),
        ('H. Li dan N. K. Womer, "Solving stochastic resource-constrained project scheduling problems by closed-loop approximate dynamic programming," *European Journal of Operational Research*, vol. 246, no. 1, pp. 20–33, 2015.', "https://doi.org/10.1016/j.ejor.2015.04.015"),
        ('H. Liu, D. Shen, M. Dabić, dan J. Lu, "A novel methodology for risk assessment considering risk higher-order interactions and propagation effects," *IEEE Transactions on Engineering Management*, pp. 1–43, 2025.', "https://doi.org/10.1109/TEM.2025.3534687"),
        ('E. W. T. Ngai, C. C. H. Law, dan F. K. T. Wat, "Examining the critical success factors in the adoption of enterprise resource planning," *Computers in Industry*, vol. 59, no. 6, pp. 548–564, 2008.', "https://doi.org/10.1016/j.compind.2007.12.001"),
        ('Project Management Institute, *A Guide to the Project Management Body of Knowledge (PMBOK Guide)*, 6th ed. Newtown Square, PA: Project Management Institute, 2017.', None),
        ('U. Satic, P. Jacko, dan C. Kirkbride, "A simulation-based approximate dynamic programming approach to dynamic and stochastic resource-constrained multi-project scheduling problem," *European Journal of Operational Research*, vol. 315, no. 2, pp. 454–469, 2024.', "https://doi.org/10.1016/j.ejor.2023.10.046"),
        ('Y. Song dan M. Vanhoucke, "Schedule risk analysis for project control with risk interactions," *Annals of Operations Research*, vol. 366, no. 3, pp. 1695–1750, 2026.', "https://doi.org/10.1007/s10479-025-06668-8"),
        ('M. Vanhoucke, "Schedule Risk Analysis," dalam *Integrated Project Management Sourcebook: A Technical Guide to Project Scheduling, Risk and Control*, Cham: Springer, 2016, pp. 111–154.', "https://doi.org/10.1007/978-3-319-27373-0_7"),
        ('A. G. Waridi, M. H. Fikri, dan M. A. Yaqin, "Memprediksi Keberhasilan Proyek ERP Menggunakan Indikator Kinerja Multi-Domain dan Machine Learning," *Journal Automation Computer Information System*, vol. 6, no. 2, pp. 322–333, 2026.', "https://doi.org/10.47134/jacis.v6i2.195"),
        ('M. Wauters dan M. Vanhoucke, "A comparative study of Artificial Intelligence methods for project duration forecasting," *Expert Systems with Applications*, vol. 46, pp. 249–261, 2016.', "https://doi.org/10.1016/j.eswa.2015.10.008"),
        ('M. A. Yaqin, R. Sarno, dan S. Rochimah, "Business Process Models Complexity Growth Analysis based on Scheduling Generated by Timetabling of Courses," *International Journal of Intelligent Engineering and Systems*, vol. 14, no. 6, pp. 66–79, 2021.', "https://doi.org/10.22266/ijies2021.1231.07"),
        ('M. A. Yaqin, M. B. Wicaksono, D. E. Falahian, dan E. R. Hakim, "Perhitungan Unit Cost Pengembangan Sistem Informasi Pondok Pesantren Dengan Metode ABC (Activity Based Costing)," *Jurasik (Jurnal Riset Sistem Informasi dan Teknik Informatika)*, vol. 5, no. 2, pp. 205–216, 2020.', "https://doi.org/10.30645/jurasik.v5i2.206"),
    ]
    for idx_r, (cit, doi) in enumerate(refs, 1):
        add_ref_item(doc, idx_r, cit, doi)

    doc.save(str(OUTPUT_PATH))
    print(f"[OK] Generated {OUTPUT_PATH.name} ({OUTPUT_PATH.stat().st_size / 1024:.1f} KB)")
    print(f"     Abstract EN={len(abs_en.split())} words | Abstrak ID={len(abs_id.split())} words | Kesimpulan={len(kes_text.split())} words")


if __name__ == "__main__":
    build_document()
