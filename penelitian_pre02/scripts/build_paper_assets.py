#!/usr/bin/env python3
"""Generator aset paper PRE-02 (4 grafik PNG 300 DPI + Draf_Paper_PRE-02.docx) & audit angka.

Seluruh angka grafik dan audit dibaca langsung dari spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx.
"""

from __future__ import annotations

import re
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
REKAP_PATH = ROOT / "spreadsheet" / "PRE-02_Rekap_8_Subproyek.xlsx"
PAPER_DIR = ROOT / "paper"
IMG_DIR = PAPER_DIR / "gambar"
MD_PATH = PAPER_DIR / "Draf_Paper_PRE-02.md"
DOCX_PATH = PAPER_DIR / "Draf_Paper_PRE-02.docx"

NAVY = "#1F4E79"
BLUE = "#4472C4"
RED = "#C0504D"
ORANGE = "#F79646"
GREEN = "#70AD47"
GRAY = "#595959"
SOFT_BG = "F2F5F9"
HDR_RGB = RGBColor(0x1F, 0x4E, 0x79)
TEXT_RGB = RGBColor(0x1A, 0x1A, 0x1A)


def id_pct(val: float) -> str:
    return f"{(val * 1000 + 0.5) // 1 / 10:.1f}%".replace(".", ",")


def id_num(val: float, nd: int = 2) -> str:
    if nd == 0:
        return str(int(round(val)))
    return f"{val:.{nd}f}".replace(".", ",")


def load_rekap_data():
    wb = openpyxl.load_workbook(REKAP_PATH, data_only=True, read_only=True)
    ws_bl = wb["Rekap_Baseline"]
    bl = []
    for r in range(5, 13):
        bl.append(
            {
                "sp": ws_bl.cell(r, 1).value,
                "t": float(ws_bl.cell(r, 5).value),
                "p_on": float(ws_bl.cell(r, 6).value),
                "p5": float(ws_bl.cell(r, 7).value),
                "p10": float(ws_bl.cell(r, 8).value),
                "avg_s": float(ws_bl.cell(r, 9).value),
                "avg_d": float(ws_bl.cell(r, 10).value),
            }
        )
    bl_avg_p5 = float(ws_bl.cell(14, 7).value)

    ws_rs = wb["Pengaruh_Resource"]
    res_map = {}
    for r in range(5, 40):
        sp = ws_rs.cell(r, 1).value
        if not sp or not str(sp).startswith("P-FNE-"):
            break
        code = str(ws_rs.cell(r, 3).value)
        res_map[(str(sp), code)] = float(ws_rs.cell(r, 7).value)

    ws_cr = wb["Pengaruh_CR_dan_Risiko"]
    cr_rows = []
    for r in range(5, 13):
        cr_rows.append(
            {
                "sp": ws_cr.cell(r, 1).value,
                "cr_lo": float(ws_cr.cell(r, 2).value),
                "s0": float(ws_cr.cell(r, 3).value),
                "cr_hi": float(ws_cr.cell(r, 4).value),
                "d_cr": float(ws_cr.cell(r, 5).value),
                "m_lo": float(ws_cr.cell(r, 6).value),
                "m_hi": float(ws_cr.cell(r, 7).value),
                "d_rk": float(ws_cr.cell(r, 8).value),
            }
        )
    cr_avg = {
        "sp": "Rata-rata",
        "cr_lo": float(ws_cr.cell(14, 2).value),
        "s0": float(ws_cr.cell(14, 3).value),
        "cr_hi": float(ws_cr.cell(14, 4).value),
        "d_cr": float(ws_cr.cell(14, 5).value),
        "m_lo": float(ws_cr.cell(14, 6).value),
        "m_hi": float(ws_cr.cell(14, 7).value),
        "d_rk": float(ws_cr.cell(14, 8).value),
    }
    wb.close()
    return bl, bl_avg_p5, res_map, cr_rows, cr_avg


def setup_mpl():
    plt.rcParams.update(
        {
            "font.family": "DejaVu Sans",
            "font.size": 9,
            "axes.edgecolor": "#CCCCCC",
            "axes.linewidth": 0.8,
            "axes.grid": True,
            "grid.color": "#E5E7EB",
            "grid.linewidth": 0.6,
            "axes.axisbelow": True,
            "figure.facecolor": "white",
        }
    )


def generate_charts(bl, bl_avg_p5, res_map, cr_rows, cr_avg):
    IMG_DIR.mkdir(parents=True, exist_ok=True)
    setup_mpl()

    labels = [x["sp"] for x in bl]
    x = np.arange(len(labels))

    # Gambar 1: Baseline S0
    fig, ax = plt.subplots(figsize=(8.6, 4.3), dpi=300)
    w = 0.36
    b1 = ax.bar(x - w / 2, [r["p5"] * 100 for r in bl], w, color=RED, label="Terlambat > 5% T (utama)")
    b2 = ax.bar(x + w / 2, [r["p10"] * 100 for r in bl], w, color=ORANGE, label="Eskalasi > 10% T (Sponsor)")
    ax.axhline(bl_avg_p5 * 100, color=NAVY, linestyle="--", linewidth=1.2, label=f"Rata-rata > 5% T ({id_pct(bl_avg_p5)})")
    for bars in (b1, b2):
        for bar in bars:
            h = bar.get_height()
            ax.text(bar.get_x() + bar.get_width() / 2, h + 1.8, f"{h:.0f}%", ha="center", va="bottom", fontsize=7.5, color="#222222", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.5, fontweight="bold")
    ax.set_ylim(0, 114)
    ax.set_ylabel("Probabilitas Keterlambatan (%)", fontweight="bold")
    ax.set_title("Probabilitas Keterlambatan Kondisi Baseline (S0) — 8 Subproyek", fontsize=11, fontweight="bold", color=NAVY, pad=12)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=3, frameon=False, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()
    fig.savefig(IMG_DIR / "gambar1_baseline_8_subproyek.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Gambar 2: Variasi Sumber Daya 1, 2, 3 (2 Panel)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.3), dpi=300, sharey=True)
    lvl = [1, 2, 3]
    series_a = [
        ("P-FNE-01 DevOps", [res_map[("P-FNE-01", "R1_DevOps1")], res_map[("P-FNE-01", "R1_DevOps2")], res_map[("P-FNE-01", "S0")]], BLUE, "o", "-"),
        ("P-FNE-01 Backend", [res_map[("P-FNE-01", "R2_Backend1")], res_map[("P-FNE-01", "R2_Backend2")], res_map[("P-FNE-01", "S0")]], RED, "s", "-"),
        ("P-FNE-02 Backend", [res_map[("P-FNE-02", "R1_Backend1")], res_map[("P-FNE-02", "R1_Backend2")], res_map[("P-FNE-02", "R1_Backend3")]], GREEN, "^", "--"),
        ("P-FNE-07 Backend", [res_map[("P-FNE-07", "R1_Backend1")], res_map[("P-FNE-07", "R1_Backend2")], res_map[("P-FNE-07", "S0")]], "#7030A0", "D", "-"),
        ("P-FNE-07 DataEng", [res_map[("P-FNE-07", "R2_DataEng1")], res_map[("P-FNE-07", "R2_DataEng2")], res_map[("P-FNE-07", "S0")]], ORANGE, "v", "--"),
    ]
    for name, ys, col, mk, ls in series_a:
        y_pct = [v * 100 for v in ys]
        ax1.plot(lvl, y_pct, color=col, marker=mk, linestyle=ls, linewidth=2.0, markersize=6.5, label=name)
    # Selective non-overlapping annotations for key saturation/cliff points
    ax1.annotate("Jenuh: 39%", xy=(2, res_map[("P-FNE-01", "R1_DevOps2")] * 100), xytext=(2.06, 29), fontsize=7.2, color=BLUE, fontweight="bold")
    ax1.annotate("100%", xy=(2, 100), xytext=(2.04, 103.5), fontsize=7.2, color="#7030A0", fontweight="bold")
    ax1.annotate("10%", xy=(2, 10), xytext=(2.05, 14.5), ha="left", fontsize=7.2, color=GREEN, fontweight="bold")
    ax1.annotate("15%", xy=(3, 15), xytext=(2.93, 6.2), ha="center", fontsize=7.2, color="#7030A0", fontweight="bold")

    ax1.set_xticks(lvl)
    ax1.set_xticklabels(["1 Orang", "2 Orang", "3 Orang"], fontsize=8.5, fontweight="bold")
    ax1.set_ylim(-4, 114)
    ax1.set_ylabel("Probabilitas Terlambat > 5% T (%)", fontweight="bold")
    ax1.set_title("(a) Peran Kunci Paralel (Multi-Role)", fontsize=10, fontweight="bold", color=NAVY, pad=8)
    ax1.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=7.6)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    series_b = [
        ("P-FNE-03 (paralel)", [res_map[("P-FNE-03", "S0")], res_map[("P-FNE-03", "R1_Tim2")], res_map[("P-FNE-03", "R1_Tim3")]], GREEN, "o", "-"),
        ("P-FNE-04 (sekuensial)", [res_map[("P-FNE-04", "S0")], res_map[("P-FNE-04", "R1_Tim2")], res_map[("P-FNE-04", "R1_Tim3")]], RED, "s", "--"),
        ("P-FNE-05 (sekuensial)", [res_map[("P-FNE-05", "S0")], res_map[("P-FNE-05", "R1_Tim2")], res_map[("P-FNE-05", "R1_Tim3")]], ORANGE, "^", "--"),
        ("P-FNE-06 (sekuensial)", [res_map[("P-FNE-06", "S0")], res_map[("P-FNE-06", "R1_Tim2")], res_map[("P-FNE-06", "R1_Tim3")]], BLUE, "D", ":"),
        ("P-FNE-08 (pool teknis)", [res_map[("P-FNE-08", "R1_Eng1")], res_map[("P-FNE-08", "S0")], res_map[("P-FNE-08", "R1_Eng3")]], GRAY, "v", "-."),
    ]
    for name, ys, col, mk, ls in series_b:
        y_pct = [v * 100 for v in ys]
        ax2.plot(lvl, y_pct, color=col, marker=mk, linestyle=ls, linewidth=2.0, markersize=6.5, label=name)
    ax2.annotate("61% → 0%", xy=(2, 0), xytext=(1.98, 10.5), ha="left", fontsize=7.4, color=GREEN, fontweight="bold")
    ax2.annotate("Datar 98%", xy=(2, 98), xytext=(2.0, 102.5), ha="center", fontsize=7.2, color=RED, fontweight="bold")
    ax2.set_xticks(lvl)
    ax2.set_xticklabels(["1 Tim/Org", "2 Tim/Org", "3 Tim/Org"], fontsize=8.5, fontweight="bold")
    ax2.set_title("(b) Paralelisasi Tim vs Rantai Sekuensial", fontsize=10, fontweight="bold", color=NAVY, pad=8)
    ax2.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2, frameon=False, fontsize=7.6)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Pengaruh Variasi Bertingkat Sumber Daya (1, 2, 3 Orang/Tim) terhadap P(>5% T)", fontsize=11, fontweight="bold", color=NAVY, y=1.02)
    plt.tight_layout()
    fig.savefig(IMG_DIR / "gambar2_variasi_resource_123.png", dpi=300, bbox_inches="tight")
    plt.close(fig)

    # Helper for CR & Risiko charts (include Rata-rata bar)
    def save_grouped_3(fname, title, vals_lo, vals_s0, vals_hi, lbl_lo, lbl_s0, lbl_hi):
        rows_lbl = labels + ["Rata-rata"]
        xp = np.arange(len(rows_lbl))
        wb_bar = 0.255
        fig, ax = plt.subplots(figsize=(9.0, 4.35), dpi=300)
        b1 = ax.bar(xp - wb_bar, [v * 100 for v in vals_lo], wb_bar, color=GREEN, label=lbl_lo)
        b2 = ax.bar(xp, [v * 100 for v in vals_s0], wb_bar, color=BLUE, label=lbl_s0)
        b3 = ax.bar(xp + wb_bar, [v * 100 for v in vals_hi], wb_bar, color=RED, label=lbl_hi)
        ax.axvline(len(labels) - 0.5, color="#888888", linestyle=":", linewidth=1.0)
        for bars in (b1, b2, b3):
            for bar in bars:
                h = bar.get_height()
                ax.text(bar.get_x() + bar.get_width() / 2, h + 1.5, f"{h:.0f}%", ha="center", va="bottom", fontsize=6.4, color="#222222", fontweight="bold")
        ax.set_xticks(xp)
        ax.set_xticklabels(rows_lbl, fontsize=8.3, fontweight="bold")
        ax.set_ylim(0, 114)
        ax.set_ylabel("Probabilitas Terlambat > 5% T (%)", fontweight="bold")
        ax.set_title(title, fontsize=10.8, fontweight="bold", color=NAVY, pad=12)
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=3, frameon=False, fontsize=8.3)
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        plt.tight_layout()
        fig.savefig(IMG_DIR / fname, dpi=300, bbox_inches="tight")
        plt.close(fig)

    save_grouped_3(
        "gambar3_pengaruh_cr_8_subproyek.png",
        "Pengaruh Rentang Acak Peluang Change Request (CR) — 8 Subproyek",
        [r["cr_lo"] for r in cr_rows] + [cr_avg["cr_lo"]],
        [r["s0"] for r in cr_rows] + [cr_avg["s0"]],
        [r["cr_hi"] for r in cr_rows] + [cr_avg["cr_hi"]],
        "CR Rendah (0%–5%)",
        "Baseline (CR 10%)",
        "CR Tinggi (20%–25%)",
    )
    save_grouped_3(
        "gambar4_pengaruh_risiko_8_subproyek.png",
        "Pengaruh Rentang Acak Faktor Mitigasi Risiko (f) — 8 Subproyek",
        [r["m_lo"] for r in cr_rows] + [cr_avg["m_lo"]],
        [r["s0"] for r in cr_rows] + [cr_avg["s0"]],
        [r["m_hi"] for r in cr_rows] + [cr_avg["m_hi"]],
        "Mitigasi Kuat (0,10–0,20)",
        "Baseline (f = 0,40)",
        "Minim Mitigasi (0,80–1,00)",
    )


def latex_to_unicode(expr: str) -> str:
    """Konversi persamaan blok LaTeX sederhana ke notasi teks matematika Unicode bersih."""
    s = expr.strip()
    s = s.replace(r"\text{round}\!", "round")
    s = s.replace(r"\text{round}", "round")
    s = s.replace(r"\left(", "(").replace(r"\right)", ")")
    s = s.replace(r"\sum_{r \in R(j)}", "∑[r ∈ R(j)] ")
    s = s.replace(r"\mathbb{I}\!", "I").replace(r"\mathbb{I}", "I")
    s = s.replace(r"^{(\text{rk})}_{i,r}", "_rk(i,r)")
    s = s.replace(r"\cdot", "·").replace(r"\,", " ").replace(r"\;", " ")
    s = s.replace(r"D_{i,j}", "D(i,j)")
    s = s.replace(r"d_j", "d(j)").replace(r"m_j", "m(j)").replace(r"c_{i,j}", "c(i,j)")
    s = s.replace(r"p_r", "p(r)").replace(r"s_r", "s(r)").replace(r"f_i", "f(i)")
    return re.sub(r"\s+", " ", s).strip()


def add_inline_formatted(para, text: str, base_size: float = 11.0, base_color=TEXT_RGB, force_italic=False, force_bold=False):
    """Parse **bold**, *italic*, dan `code` inline tanpa meninggalkan marker Markdown."""
    # Unescape dollar formulas if any inline
    text = text.replace("$", "")
    token_re = re.compile(r"(\*\*\*.*?\*\*\*|\*\*.*?\*\*|\*[^*\n]+\*|`[^`\n]+`)")
    pos = 0
    for m in token_re.finditer(text):
        if m.start() > pos:
            r = para.add_run(text[pos : m.start()])
            r.font.name = "Times New Roman"
            r.font.size = Pt(base_size)
            r.font.color.rgb = base_color
            r.italic = force_italic
            r.bold = force_bold
        tok = m.group(0)
        if tok.startswith("***"):
            inner, b, it = tok[3:-3], True, True
        elif tok.startswith("**"):
            inner, b, it = tok[2:-2], True, force_italic
        elif tok.startswith("*"):
            inner, b, it = tok[1:-1], force_bold, True
        else:
            inner, b, it = tok[1:-1], force_bold, force_italic
        r = para.add_run(inner)
        r.font.name = "Times New Roman"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.bold = b
        r.italic = it
        pos = m.end()
    if pos < len(text):
        r = para.add_run(text[pos:])
        r.font.name = "Times New Roman"
        r.font.size = Pt(base_size)
        r.font.color.rgb = base_color
        r.italic = force_italic
        r.bold = force_bold


def set_cell_shading(cell, fill_hex: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def set_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="8" w:space="0" w:color="1F4E79"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="1F4E79"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>'
        '<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)


def build_docx_from_md():
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(2.2)
        sec.bottom_margin = Cm(2.2)
        sec.left_margin = Cm(2.3)
        sec.right_margin = Cm(2.3)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(11)
    normal.font.color.rgb = TEXT_RGB

    lines = MD_PATH.read_text(encoding="utf-8").splitlines()
    i = 0
    in_refs = False
    while i < len(lines):
        raw = lines[i].rstrip()
        line = raw.strip()

        if not line or line == "---":
            i += 1
            continue

        # Display equation block $$...$$
        if line.startswith("$$") and line.endswith("$$") and len(line) > 4:
            eq_txt = latex_to_unicode(line[2:-2])
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(eq_txt)
            r.font.name = "Times New Roman"
            r.font.size = Pt(10.5)
            r.italic = True
            r.bold = True
            r.font.color.rgb = HDR_RGB
            i += 1
            continue

        # Image ![caption](path)
        m_img = re.match(r"^!\[(.*?)\]\((.*?)\)$", line)
        if m_img:
            cap, rel = m_img.group(1), m_img.group(2)
            img_path = PAPER_DIR / rel
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(8)
            p_img.paragraph_format.space_after = Pt(3)
            p_img.add_run().add_picture(str(img_path), width=Cm(15.6))

            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_after = Pt(10)
            add_inline_formatted(p_cap, cap, base_size=9.5, base_color=RGBColor(0x44, 0x44, 0x44), force_italic=True)
            i += 1
            continue

        # Markdown table
        if line.startswith("|"):
            tbl_lines = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                tbl_lines.append(lines[i].strip())
                i += 1
            rows_raw = []
            aligns = []
            for idx_tl, tl in enumerate(tbl_lines):
                cells = [c.strip() for c in tl.strip("|").split("|")]
                if idx_tl == 1 and all(re.match(r"^:?-+:?$", c) for c in cells):
                    for c in cells:
                        if c.startswith(":") and c.endswith(":"):
                            aligns.append(WD_ALIGN_PARAGRAPH.CENTER)
                        elif c.endswith(":"):
                            aligns.append(WD_ALIGN_PARAGRAPH.RIGHT)
                        else:
                            aligns.append(WD_ALIGN_PARAGRAPH.LEFT)
                    continue
                rows_raw.append(cells)

            n_cols = len(rows_raw[0])
            table = doc.add_table(rows=len(rows_raw), cols=n_cols)
            table.alignment = WD_TABLE_ALIGNMENT.CENTER
            table.autofit = True
            set_table_borders(table)

            f_sz = 7.8 if n_cols >= 11 else (8.4 if n_cols >= 8 else 9.0)
            for ri, rcells in enumerate(rows_raw):
                tr_el = table.rows[ri]._tr
                tr_pr = tr_el.get_or_add_trPr()
                tr_pr.append(OxmlElement("w:cantSplit"))
                if ri == 0:
                    tr_pr.append(OxmlElement("w:tblHeader"))
                for ci, ctext in enumerate(rcells):
                    cell = table.cell(ri, ci)
                    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                    # Compact cell padding
                    tc_pr = cell._tc.get_or_add_tcPr()
                    tc_mar = parse_xml(
                        f'<w:tcMar {nsdecls("w")}>'
                        '<w:top w:w="50" w:type="dxa"/><w:bottom w:w="50" w:type="dxa"/>'
                        '<w:left w:w="70" w:type="dxa"/><w:right w:w="70" w:type="dxa"/>'
                        "</w:tcMar>"
                    )
                    tc_pr.append(tc_mar)
                    p = cell.paragraphs[0]
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    p.paragraph_format.line_spacing = 1.05
                    if ri == 0:
                        set_cell_shading(cell, "1F4E79")
                        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        add_inline_formatted(p, ctext, base_size=f_sz, base_color=RGBColor(0xFF, 0xFF, 0xFF), force_bold=True)
                    else:
                        is_sum_row = ctext.startswith("**Total") or ctext.startswith("**Rata-rata") or rcells[0].startswith("**Total") or rcells[0].startswith("**Rata-rata")
                        if is_sum_row:
                            set_cell_shading(cell, "D9E1F2")
                        elif ri % 2 == 0:
                            set_cell_shading(cell, SOFT_BG)
                        p.alignment = aligns[ci] if ci < len(aligns) else WD_ALIGN_PARAGRAPH.LEFT
                        add_inline_formatted(p, ctext, base_size=f_sz, base_color=TEXT_RGB, force_bold=is_sum_row)

            sp = doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(6)
            continue

        # Headings
        if line.startswith("# "):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(8)
            add_inline_formatted(p, line[2:].strip(), base_size=15.5, base_color=HDR_RGB, force_bold=True)
            i += 1
            continue
        if line.startswith("## "):
            ht = line[3:].strip()
            in_refs = ht.lower().startswith("daftar pustaka")
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(12)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True
            p_bdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="1F4E79"/></w:pBdr>')
            p._p.get_or_add_pPr().append(p_bdr)
            add_inline_formatted(p, ht, base_size=12.5, base_color=HDR_RGB, force_bold=True)
            i += 1
            continue
        if line.startswith("### "):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(9)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.keep_with_next = True
            add_inline_formatted(p, line[4:].strip(), base_size=11.0, base_color=HDR_RGB, force_bold=True)
            i += 1
            continue

        # Author / affiliation header lines right below title
        if i <= 6 and (line.startswith("**Mukti Baskara") or line.startswith("¹Program Studi") or line.startswith("*(Draf Lengkap")):
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(3)
            add_inline_formatted(p, line, base_size=10.0 if line.startswith("**Mukti") else 9.0, base_color=RGBColor(0x33, 0x33, 0x33))
            i += 1
            continue

        # Bullet / numbered list
        if line.startswith("- ") or line.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.15
            add_inline_formatted(p, line[2:].strip(), base_size=10.5)
            i += 1
            continue
        m_num = re.match(r"^(\d+)\.\s+(.*)$", line)
        if m_num:
            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.left_indent = Cm(0.65)
            p.paragraph_format.first_line_indent = Cm(-0.45)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.15
            add_inline_formatted(p, f"**{m_num.group(1)}.** {m_num.group(2)}", base_size=10.5)
            i += 1
            continue

        # Regular paragraph (hanging indent in References)
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if in_refs else WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_after = Pt(5)
        if in_refs:
            p.paragraph_format.left_indent = Cm(0.9)
            p.paragraph_format.first_line_indent = Cm(-0.9)
        add_inline_formatted(p, line, base_size=10.0 if in_refs else 10.5)
        i += 1

    doc.save(DOCX_PATH)


def extract_docx_text(path: Path) -> str:
    doc = Document(str(path))
    parts = [p.text for p in doc.paragraphs]
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                parts.append(cell.text)
    return "\n".join(parts)


def audit_paper(bl, bl_avg_p5, cr_rows, cr_avg):
    md_txt = MD_PATH.read_text(encoding="utf-8")
    docx_txt = extract_docx_text(DOCX_PATH)
    errors = []

    # 1. Check all core numbers present in BOTH md and docx
    checks = []
    for r in bl:
        checks.extend(
            [
                (f"{r['sp']} T", id_num(r["t"], 0)),
                (f"{r['sp']} P(>5%T)", id_pct(r["p5"])),
                (f"{r['sp']} P(>10%T)", id_pct(r["p10"])),
                (f"{r['sp']} AvgSelesai", id_num(r["avg_s"], 2)),
                (f"{r['sp']} AvgTelat", id_num(r["avg_d"], 2)),
            ]
        )
    checks.append(("Avg P(>5%T)", id_pct(bl_avg_p5)))
    for r in cr_rows + [cr_avg]:
        tag = r["sp"]
        checks.extend(
            [
                (f"{tag} CR_lo", id_pct(r["cr_lo"])),
                (f"{tag} CR_hi", id_pct(r["cr_hi"])),
                (f"{tag} dCR", "+" + id_pct(r["d_cr"])),
                (f"{tag} Mit_lo", id_pct(r["m_lo"])),
                (f"{tag} Mit_hi", id_pct(r["m_hi"])),
                (f"{tag} dRk", "+" + id_pct(r["d_rk"])),
            ]
        )

    for label, needle in checks:
        if needle not in md_txt:
            errors.append(f"MD missing {label}: '{needle}'")
        if needle not in docx_txt:
            errors.append(f"DOCX missing {label}: '{needle}'")

    # 2. Check no raw markdown/LaTeX artifacts leaked into docx
    bad_tokens = ["**", "![", "\\frac", "\\sum", "\\text{", "\\mathbb", "$$"]
    for bt in bad_tokens:
        if bt in docx_txt:
            errors.append(f"DOCX contains raw token '{bt}'")

    # 3. Check 4 images exist
    for fn in [
        "gambar1_baseline_8_subproyek.png",
        "gambar2_variasi_resource_123.png",
        "gambar3_pengaruh_cr_8_subproyek.png",
        "gambar4_pengaruh_risiko_8_subproyek.png",
    ]:
        p = IMG_DIR / fn
        if not p.exists() or p.stat().st_size < 20_000:
            errors.append(f"Missing/small image: {fn}")

    print(f"CHARTS: 4 PNG generated in {IMG_DIR}")
    print(f"DOCX  : {DOCX_PATH.name} ({DOCX_PATH.stat().st_size / 1024:.1f} KB)")
    print(f"MD    : {MD_PATH.name} ({MD_PATH.stat().st_size / 1024:.1f} KB, {len(md_txt.split()):,} words)")
    print(f"AUDIT : {len(checks)} numeric checks, {len(errors)} errors")
    for e in errors:
        print("  ERR:", e)
    if errors:
        raise SystemExit(1)


def main():
    bl, bl_avg_p5, res_map, cr_rows, cr_avg = load_rekap_data()
    generate_charts(bl, bl_avg_p5, res_map, cr_rows, cr_avg)
    build_docx_from_md()
    audit_paper(bl, bl_avg_p5, cr_rows, cr_avg)


if __name__ == "__main__":
    main()
