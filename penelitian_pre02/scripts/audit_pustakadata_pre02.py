#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Audit kepatuhan 100% naskah Paper_PustakaData_PRE-02.docx terhadap Template Jurnal Pustaka Data 2026."""

from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import docx
import openpyxl
from lxml import etree

ROOT = Path(__file__).resolve().parent.parent
DOC_PATH = ROOT / "paper" / "Paper_PustakaData_PRE-02.docx"
REKAP_PATH = ROOT / "spreadsheet" / "PRE-02_Rekap_8_Subproyek.xlsx"
BENCH_PATH = ROOT / "spreadsheet" / "arsip_lama" / "versi_v2_rumus" / "PRE-02_sesuai_paper.xlsx"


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


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", s.strip())


def main():
    print("=== AUDIT KEPATUHAN TEMPLATE JURNAL PUSTAKA DATA 2026 (PRE-02) ===")
    doc = docx.Document(str(DOC_PATH))
    sec = doc.sections[0]
    print(f"File   : {DOC_PATH.name} ({DOC_PATH.stat().st_size / 1024:.1f} KB)")
    print(f"Layout : {sec.page_width.cm:.1f}x{sec.page_height.cm:.1f}cm | margins=({sec.top_margin.cm:.1f}/{sec.left_margin.cm:.1f}/{sec.bottom_margin.cm:.1f}/{sec.right_margin.cm:.1f}cm)")
    print(f"Header tables: {len(sec.header.tables)} | Footer: {[p.text.strip() for p in sec.footer.paragraphs if p.text.strip()]}")

    p_texts = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
    title_txt = p_texts[0]
    print(f"\nJudul ({len(title_txt.split())} kata, maks 15): {title_txt}")
    print("Penulis :", p_texts[1])
    for i in range(2, 6):
        print(f"Afiliasi {i - 1}:", p_texts[i])
    print("Korespondensi:", p_texts[6])

    abs_paras = [p.text.strip() for p in doc.tables[1].rows[0].cells[0].paragraphs if p.text.strip()]
    en_abs, en_kw = abs_paras[1], abs_paras[2]
    id_abs, id_kw = abs_paras[4], abs_paras[5]
    print(f"\nKotak Abstrak (EN -> ID):")
    print(f"  Abstract EN : {len(en_abs.split())} kata (syarat 150-250) | ';' count={en_kw.count(';')}")
    print(f"  Abstrak ID  : {len(id_abs.split())} kata (syarat 150-250) | ';' count={id_kw.count(';')}")

    req_h1 = [
        "1. Pendahuluan",
        "2. Metode Penelitian",
        "3. Hasil dan Pembahasan",
        "4. Kesimpulan",
        "Ucapan Terimakasih dan Pernyataan Pendanaan",
        "Pernyataan Penggunaan AI",
        "Pernyataan Kontribusi Penulis",
        "Pernyataan Konflik Kepentingan",
        "References",
    ]
    sections_map: dict[str, list[str]] = {}
    curr = "PRE"
    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        if t in req_h1:
            curr = t
            sections_map[curr] = []
        else:
            sections_map.setdefault(curr, []).append(t)

    print("\n=== KELENGKAPAN 9 HEADING 1 WAJIB ===")
    for h in req_h1:
        plist = sections_map.get(h, [])
        wc = sum(len(x.split()) for x in plist)
        print(f"  {h:44s}: {wc:4d} kata ({len(plist)} paragraf)")

    kes_paras = sections_map.get("4. Kesimpulan", [])
    kes_wc = sum(len(x.split()) for x in kes_paras)
    kes_cites = re.findall(r"\[\d+\]", " ".join(kes_paras))
    print(f"\nKesimpulan 1 paragraf ({kes_wc} kata, syarat 150-200), bebas sitasi: {len(kes_paras) == 1 and 150 <= kes_wc <= 200 and len(kes_cites) == 0}")

    omml_count = sum(1 for p in doc.paragraphs if p._element.xpath('.//*[local-name()="oMath"]'))
    img_widths_cm = [round(s.width.cm, 2) for s in doc.inline_shapes]
    # 5 gambar isi (13.8 cm) + 1 logo Jurnal Pustaka Data di tabel metadata (2.11 cm) = 6 inline shapes
    content_imgs = [w for w in img_widths_cm if w > 5.0]
    print(f"OMML Equations: {omml_count} | Inline Images: {len(doc.inline_shapes)} (1 logo + {len(content_imgs)} gambar isi, widths cm: {img_widths_cm}) | Total Tables: {len(doc.tables)}")

    ref_paras = [p for p in doc.paragraphs if p.text.strip().startswith("[") and "\t" in p.text]
    body_all = "\n".join(
        sections_map.get("1. Pendahuluan", [])
        + sections_map.get("2. Metode Penelitian", [])
        + sections_map.get("3. Hasil dan Pembahasan", [])
    )
    cited = {int(m) for m in re.findall(r"\[(\d+)\]", body_all)}
    listed = {int(re.match(r"\[(\d+)\]", p.text.strip()).group(1)) for p in ref_paras}
    hyper_cnt = sum(1 for p in ref_paras if p._element.xpath('.//*[local-name()="hyperlink"]'))
    print(f"Referensi IEEE: {len(ref_paras)} (min 15) | Tersitasi: {len(cited)} | Yatim: {sorted(listed - cited)} | Undefined: {sorted(cited - listed)} | DOI Hyperlink aktif: {hyper_cnt}")

    full_txt = "\n".join([p.text for p in doc.paragraphs])
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                full_txt += "\n" + "\n".join(p.text for p in c.paragraphs)
    wb = openpyxl.load_workbook(REKAP_PATH, data_only=True)
    ws_pf = wb["Profil_8_Subproyek"]
    ws_bl = wb["Rekap_Baseline"]
    ws_rs = wb["Pengaruh_Resource"]
    ws_cr = wb["Pengaruh_CR_dan_Risiko"]
    num_misses = []
    for r in range(5, 13):
        for col in (7, 8):
            s = id_pct(float(ws_bl.cell(r, col).value))
            if s not in full_txt:
                num_misses.append(f"BL R{r}C{col}: {s}")
        for col in (2, 4, 6, 7):
            s = id_pct(float(ws_cr.cell(r, col).value))
            if s not in full_txt:
                num_misses.append(f"CR R{r}C{col}: {s}")

    # Paritas sel-per-sel penuh pada 5 tabel numerik (Tabel 2..Tabel 6 -> doc.tables[3..7])
    table_mismatches = []

    # Tabel 2 (doc.tables[3]): Profil_8_Subproyek
    t2 = doc.tables[3]
    for r in range(1, 9):
        cells = [norm(x.text) for x in t2.rows[r].cells]
        xr = 4 + r
        exp = [
            str(ws_pf.cell(xr, 1).value),
            str(ws_pf.cell(xr, 2).value),
            str(int(ws_pf.cell(xr, 4).value)),
            str(int(ws_pf.cell(xr, 5).value)),
            id_num(float(ws_pf.cell(xr, 6).value), 2),
            str(int(round(float(ws_pf.cell(xr, 7).value)))),
            str(ws_pf.cell(xr, 8).value),
            str(ws_pf.cell(xr, 9).value),
        ]
        for ci, (a, e) in enumerate(zip(cells, exp)):
            if a != e:
                table_mismatches.append(f"T2 R{r}C{ci}: '{a}' != '{e}'")

    # Tabel 3 (doc.tables[4]): Rekap_Baseline + P01..P08!B14
    t3 = doc.tables[4]
    for r in range(1, 9):
        cells = [norm(x.text) for x in t3.rows[r].cells]
        xr = 4 + r
        wp = openpyxl.load_workbook(ROOT / "spreadsheet" / f"PRE-02_Simulasi_P0{r}.xlsx", data_only=True, read_only=True)
        se = float(wp["Hasil_dan_Perbandingan"]["B14"].value)
        wp.close()
        exp = [
            str(ws_bl.cell(xr, 1).value),
            str(int(round(float(ws_bl.cell(xr, 5).value)))),
            id_pct(float(ws_bl.cell(xr, 6).value)),
            id_pct(float(ws_bl.cell(xr, 7).value)),
            id_pct(se),
            id_pct(float(ws_bl.cell(xr, 8).value)),
            id_num(float(ws_bl.cell(xr, 9).value), 2),
            id_snum(float(ws_bl.cell(xr, 10).value), 2),
            str(ws_bl.cell(xr, 11).value).replace(".", ","),
            str(ws_bl.cell(xr, 12).value).replace("hari", "h"),
        ]
        for ci, (a, e) in enumerate(zip(cells, exp)):
            if a != e:
                table_mismatches.append(f"T3 R{r}C{ci}: '{a}' != '{e}'")
    c_t3_avg = [norm(x.text) for x in t3.rows[9].cells]
    exp_t3_avg = [
        "Rata-rata", id_num(float(ws_bl.cell(14, 5).value), 1), id_pct(float(ws_bl.cell(14, 6).value)),
        id_pct(float(ws_bl.cell(14, 7).value)), "—", id_pct(float(ws_bl.cell(14, 8).value)),
        id_num(float(ws_bl.cell(14, 9).value), 2), id_snum(float(ws_bl.cell(14, 10).value), 2), "—", "—",
    ]
    for ci, (a, e) in enumerate(zip(c_t3_avg, exp_t3_avg)):
        if a != e:
            table_mismatches.append(f"T3 AVG C{ci}: '{a}' != '{e}'")

    # Tabel 4 (doc.tables[5]): Pengaruh_Resource (22 baris + identik sekuensial P04/05/06/08)
    t4 = doc.tables[5]
    xl_res = {}
    for xr in range(5, 45):
        sp = ws_rs.cell(xr, 1).value
        if not sp or not str(sp).startswith("P-FNE-"):
            break
        xl_res[(str(sp), str(ws_rs.cell(xr, 3).value))] = [ws_rs.cell(xr, c).value for c in range(1, 13)]
    t4_codes = [
        ("P-FNE-01", "S0"), ("P-FNE-01", "R1_DevOps1"), ("P-FNE-01", "R1_DevOps2"),
        ("P-FNE-01", "R2_Backend1"), ("P-FNE-01", "R2_Backend2"),
        ("P-FNE-02", "S0"), ("P-FNE-02", "R1_Backend1"), ("P-FNE-02", "R1_Backend2"),
        ("P-FNE-02", "R1_Backend3"), ("P-FNE-02", "R2_QA1"),
        ("P-FNE-03", "S0"), ("P-FNE-03", "R1_Tim2"), ("P-FNE-03", "R1_Tim3"),
        ("P-FNE-04", "S0"), ("P-FNE-05", "S0"), ("P-FNE-06", "S0"),
        ("P-FNE-07", "S0"), ("P-FNE-07", "R1_Backend1"), ("P-FNE-07", "R1_Backend2"),
        ("P-FNE-07", "R2_DataEng1"), ("P-FNE-07", "R2_DataEng2"),
        ("P-FNE-08", "S0"),
    ]
    for r_idx, (sp, code) in enumerate(t4_codes, 1):
        cells = [norm(x.text) for x in t4.rows[r_idx].cells]
        v = xl_res[(sp, code)]
        exp = [
            sp, cells[1], str(int(round(float(v[4])))), id_pct(float(v[5])), id_pct(float(v[6])),
            id_dpct(float(v[7])), id_pct(float(v[8])), id_num(float(v[9]), 2), id_snum(float(v[10]), 2),
        ]
        for ci, (a, e) in enumerate(zip(cells, exp)):
            if a != e:
                table_mismatches.append(f"T4 R{r_idx} ({sp} {code}) C{ci}: '{a}' != '{e}'")
    for sp in ("P-FNE-04", "P-FNE-05", "P-FNE-06", "P-FNE-08"):
        sub = [v for (k_sp, _), v in xl_res.items() if k_sp == sp]
        base_v = sub[0][4:11]
        for row_v in sub[1:]:
            if row_v[4:11] != base_v:
                table_mismatches.append(f"T4 SEQ NON-IDENTICAL {sp} {row_v[2]}")

    # Tabel 5 (doc.tables[6]): Pengaruh_CR_dan_Risiko
    t5 = doc.tables[6]
    for r in range(1, 9):
        cells = [norm(x.text) for x in t5.rows[r].cells]
        xr = 4 + r
        exp = [
            str(ws_cr.cell(xr, 1).value), id_pct(float(ws_cr.cell(xr, 2).value)),
            id_pct(float(ws_cr.cell(xr, 3).value)), id_pct(float(ws_cr.cell(xr, 4).value)),
            id_dpct(float(ws_cr.cell(xr, 5).value)), id_pct(float(ws_cr.cell(xr, 6).value)),
            id_pct(float(ws_cr.cell(xr, 7).value)), id_dpct(float(ws_cr.cell(xr, 8).value)),
        ]
        for ci, (a, e) in enumerate(zip(cells, exp)):
            if a != e:
                table_mismatches.append(f"T5 R{r}C{ci}: '{a}' != '{e}'")
    c_t5_avg = [norm(x.text) for x in t5.rows[9].cells]
    exp_t5_avg = [
        "Rata-rata 8 Subproyek", id_pct(float(ws_cr.cell(14, 2).value)),
        id_pct(float(ws_cr.cell(14, 3).value)), id_pct(float(ws_cr.cell(14, 4).value)),
        id_dpct(float(ws_cr.cell(14, 5).value)), id_pct(float(ws_cr.cell(14, 6).value)),
        id_pct(float(ws_cr.cell(14, 7).value)), id_dpct(float(ws_cr.cell(14, 8).value)),
    ]
    for ci, (a, e) in enumerate(zip(c_t5_avg, exp_t5_avg)):
        if a != e:
            table_mismatches.append(f"T5 AVG C{ci}: '{a}' != '{e}'")

    # Tabel 6 (doc.tables[7]): Benchmark 1.000 iterasi (PRE-02_sesuai_paper.xlsx)
    t6 = doc.tables[7]
    wbp = openpyxl.load_workbook(BENCH_PATH, data_only=True, read_only=True)
    ws_d = wbp["Dataset"]
    hdr = next(ws_d.iter_rows(min_row=1, max_row=1, values_only=True))
    i_sp, i_tm, i_d, i_p5 = hdr.index("Subproyek"), hdr.index("Titik_Monitoring"), hdr.index("Keterlambatan_Akhir_Hari"), hdr.index("Telat_Lebih_5_Persen")
    acc = defaultdict(list)
    for row in ws_d.iter_rows(min_row=2, values_only=True):
        if row[i_sp] and row[i_tm] == 0.25:
            acc[str(row[i_sp])].append((float(row[i_p5]), float(row[i_d])))
    wbp.close()
    for r in range(1, 9):
        cells = [norm(x.text) for x in t6.rows[r].cells]
        xr = 4 + r
        sp = str(ws_bl.cell(xr, 1).value)
        bp5 = sum(x[0] for x in acc[sp]) / len(acc[sp])
        bd = sum(x[1] for x in acc[sp]) / len(acc[sp])
        s0p5 = float(ws_bl.cell(xr, 7).value)
        s0d = float(ws_bl.cell(xr, 10).value)
        t_val = int(round(float(ws_bl.cell(xr, 5).value)))
        exp = [sp, str(t_val), id_pct(s0p5), id_pct(bp5), id_dpct(s0p5 - bp5), f"{id_num(s0d)} h", f"{id_num(bd)} h"]
        for ci, (a, e) in enumerate(zip(cells, exp)):
            if a != e:
                table_mismatches.append(f"T6 R{r}C{ci}: '{a}' != '{e}'")

    wb.close()
    print(f"Audit angka vs Rekap: {len(num_misses)} mismatch {num_misses[:5]}")
    print(f"Paritas sel-per-sel Tabel 2..6: {len(table_mismatches)} mismatch {table_mismatches[:5]}")

    bad_flags = ["[Nama Alat AI]", "[Penulis 1]", "Daftar Periksa", "Completed by Author", "**", "![", "\\frac", "`"]
    bad_hits = {f: full_txt.count(f) for f in bad_flags if full_txt.count(f) > 0}
    # Check stray single asterisks in body paragraphs (after author block)
    body_txt_only = "\n".join(p.text for p in doc.paragraphs[9:])
    stray_ast = body_txt_only.count("*")
    if stray_ast > 0:
        bad_hits["stray_*_in_body"] = stray_ast
    print(f"Flag negatif ditemukan: {bad_hits}")

    total_words = sum(len(p.text.split()) for p in doc.paragraphs)
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                total_words += sum(len(p.text.split()) for p in c.paragraphs)
    print(f"Total Kata (body + tabel): {total_words:,} kata")

    # Cek 0 subscript mentah / LaTeX di paragraf body
    raw_sub_hits = []
    for idx_p, p in enumerate(doc.paragraphs):
        txt = p.text
        if "http" in txt or ".xlsx" in txt:
            continue
        hits = re.findall(r"[A-Za-z0-9]+_\{?[A-Za-z0-9,]+\}?|[\{\}\^\\]", txt)
        hits = [
            h for h in hits
            if not h.startswith(("PRE-02_", "PRE_", "Rekap_", "Parameter_", "verify_", "Hasil_", "Pengaruh_"))
            and h != "_xlfn"
        ]
        if hits:
            raw_sub_hits.append(f"P{idx_p:02d}:{hits}")
    print(f"Raw subscripts/LaTeX di body: {len(raw_sub_hits)} {raw_sub_hits[:5]}")

    with zipfile.ZipFile(DOC_PATH, "r") as z:
        xmls = [n for n in z.namelist() if n.endswith(".xml") or n.endswith(".rels")]
        for xf in xmls:
            etree.fromstring(z.read(xf))
        rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        dxml = z.read("word/document.xml").decode("utf-8")
        hlinks = [
            (rel.attrib["Id"], rel.attrib["Target"], f'r:id="{rel.attrib["Id"]}"' in dxml)
            for rel in rels
            if "hyperlink" in rel.attrib.get("Type", "")
        ]
    orphan_template_doi = any("10.55382/jurnalpustakadata.v4i1.1894" in tgt for _, tgt, _ in hlinks)
    all_hlinks_used = all(u for _, _, u in hlinks)
    clean_rels_ok = len(hlinks) == 21 and all_hlinks_used and not orphan_template_doi
    print(f"Hyperlink rels: {len(hlinks)} total | semua terpakai: {all_hlinks_used} | DOI template yatim: {orphan_template_doi}")
    print(f"XML integrity OK ({len(xmls)} XML/rels)")

    checks = {
        "title_le_15": len(title_txt.split()) <= 15,
        "margins_2cm": abs(sec.top_margin.cm - 2.0) < 0.05 and abs(sec.left_margin.cm - 2.0) < 0.05,
        "abs_en_150_250": 150 <= len(en_abs.split()) <= 250 and en_kw.count(";") >= 3,
        "abs_id_150_250": 150 <= len(id_abs.split()) <= 250 and id_kw.count(";") >= 3,
        "all_9_h1": all(h in sections_map for h in req_h1),
        "kesimpulan_ok": len(kes_paras) == 1 and 150 <= kes_wc <= 200 and len(kes_cites) == 0,
        "omml_5": omml_count == 5,
        "imgs_5_le_14cm": len(content_imgs) == 5 and all(w <= 14.05 for w in content_imgs),
        "tables_9": len(doc.tables) == 9,
        "refs_ge_15_all_cited": len(ref_paras) >= 15 and not (listed - cited) and not (cited - listed) and hyper_cnt >= 15,
        "zero_num_misses": len(num_misses) == 0,
        "table_cell_parity_ok": len(table_mismatches) == 0,
        "zero_raw_subscripts": len(raw_sub_hits) == 0,
        "clean_hyperlink_rels_21": clean_rels_ok,
        "zero_bad_flags": len(bad_hits) == 0,
    }
    failed = [k for k, v in checks.items() if not v]
    print(f"\nSTATUS AKHIR AUDIT: {'LULUS 100%' if not failed else 'GAGAL -> ' + str(failed)}")
    if failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()
