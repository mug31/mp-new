#!/usr/bin/env python3
"""Skrip audit independen menyeluruh untuk seluruh 9 spreadsheet aktif PRE-02.

Tidak memanggil evaluate_subproject() atau logika simulator dari generator;
seluruh pengecekan membaca XML (<f> dan <v>) secara langsung dari berkas .xlsx
dan membandingkan terhadap PMP/v2 serta benchmark PRE-02_sesuai_paper.xlsx.
"""

from __future__ import annotations

import math
import re
import statistics
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "spreadsheet"
SRC_DIR = OUT_DIR / "arsip_lama" / "versi_v2_rumus"

NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
ERROR_TOKENS = {"#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "#CALC!", "#SPILL!"}

EXPECTED_T = {1: 131, 2: 232, 3: 220, 4: 120, 5: 123, 6: 120, 7: 128, 8: 62}
EXPECTED_ACTS = {1: 40, 2: 153, 3: 16, 4: 6, 5: 14, 6: 12, 7: 77, 8: 19}
EXPECTED_RISKS = {1: 17, 2: 9, 3: 22, 4: 18, 5: 29, 6: 13, 7: 12, 8: 28}


def balanced_parens(formula: str) -> bool:
    depth = 0
    in_str = False
    i = 0
    while i < len(formula):
        ch = formula[i]
        if ch == '"':
            if in_str and i + 1 < len(formula) and formula[i + 1] == '"':
                i += 2
                continue
            in_str = not in_str
        elif not in_str:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
                if depth < 0:
                    return False
        i += 1
    return depth == 0 and not in_str


def audit_xml_portability(path: Path) -> tuple[int, list[str]]:
    errors: list[str] = []
    n_formulas = 0
    with zipfile.ZipFile(path, "r") as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        calc_pr = wb_xml.find(f"{NS_MAIN}calcPr")
        if calc_pr is None or calc_pr.attrib.get("fullCalcOnLoad") != "1":
            errors.append(f"{path.name}: fullCalcOnLoad != '1'")

        for name in z.namelist():
            if not (name.startswith("xl/worksheets/sheet") and name.endswith(".xml")):
                continue
            sroot = ET.fromstring(z.read(name))
            for c in sroot.findall(f".//{NS_MAIN}sheetData/{NS_MAIN}row/{NS_MAIN}c"):
                ref = c.attrib.get("r", "")
                ctype = c.attrib.get("t", "")
                f_el = c.find(f"{NS_MAIN}f")
                v_el = c.find(f"{NS_MAIN}v")
                if ctype == "e" or (v_el is not None and v_el.text in ERROR_TOKENS):
                    errors.append(f"{path.name}:{name}!{ref} error value={v_el.text if v_el is not None else ctype}")
                if f_el is not None and f_el.text is not None:
                    n_formulas += 1
                    ftxt = f_el.text
                    if "_xlfn." in ftxt:
                        errors.append(f"{path.name}:{name}!{ref} contains _xlfn.: {ftxt[:80]}")
                    if not balanced_parens(ftxt):
                        errors.append(f"{path.name}:{name}!{ref} unbalanced parens: {ftxt[:80]}")
                    if v_el is None or v_el.text is None or v_el.text == "":
                        errors.append(f"{path.name}:{name}!{ref} missing cached <v>")
    return n_formulas, errors


def load_wb_maps(path: Path):
    wb_f = openpyxl.load_workbook(path, data_only=False, read_only=True)
    wb_v = openpyxl.load_workbook(path, data_only=True, read_only=True)
    vals: dict[str, dict[tuple[int, int], object]] = {}
    forms: dict[str, dict[tuple[int, int], str]] = {}
    for s in wb_v.sheetnames:
        vd = {}
        for r_i, row in enumerate(wb_v[s].iter_rows(values_only=True), 1):
            for c_i, v in enumerate(row, 1):
                if v is not None:
                    vd[(r_i, c_i)] = v
        vals[s] = vd
        fd = {}
        for r_i, row in enumerate(wb_f[s].iter_rows(values_only=True), 1):
            for c_i, v in enumerate(row, 1):
                if isinstance(v, str) and v.startswith("="):
                    fd[(r_i, c_i)] = v
        forms[s] = fd
    sheets = list(wb_v.sheetnames)
    wb_f.close()
    wb_v.close()
    return sheets, vals, forms


def make_getter(vals):
    def get_val(default_sheet: str, ref: str):
        m = re.match(r"^(?:'?([^'!]+)'?!)?\$?([A-Z]+)\$?(\d+)$", ref.strip())
        if not m:
            raise ValueError(f"Bad cell ref: {ref}")
        sh = m.group(1) or default_sheet
        col = column_index_from_string(m.group(2))
        row = int(m.group(3))
        return vals[sh].get((row, col))
    return get_val


def eval_dur_formula(ftxt: str, sheet: str, get_val) -> float:
    """Evaluasi independen formula Dur_* langsung dari string <f>."""
    # Format: =ROUND({base_expr}*(1+{cr_expr}){r_expr},4)
    assert ftxt.startswith("=ROUND(") and ftxt.endswith(",4)"), f"Unexpected Dur formula: {ftxt}"
    inner = ftxt[len("=ROUND("):-3]
    # Base expr: either Jadwal_dan_Resource!$C$4 or (Jadwal_dan_Resource!$C$4*2.0000)
    m_base = re.match(
        r"^(?:\(([^*()]+)\*([0-9.]+)\)|([^*(]+))\*\(1\+IF\(([^,]+)<([^,]+),IF\(([^,]+)<([^,]+),([^+]+)\+([^*]+)\*\(([^-]+)-([^)]+)\),IF\(([^,]+)<([^,]+),([^,]+),([^)]+)\)\),0\)\)(.*)$",
        inner,
    )
    if not m_base:
        raise ValueError(f"Cannot parse Dur formula: {ftxt}")
    if m_base.group(1) is not None:
        base = float(get_val(sheet, m_base.group(1))) * float(m_base.group(2))
    else:
        base = float(get_val(sheet, m_base.group(3)))

    u_cr = float(get_val(sheet, m_base.group(4)))
    p_cr = float(get_val(sheet, m_base.group(5)))
    u_cls1 = float(get_val(sheet, m_base.group(6)))
    cum1 = float(get_val(sheet, m_base.group(7)))
    lo1 = float(get_val(sheet, m_base.group(8)))
    u_mag = float(get_val(sheet, m_base.group(9)))
    hi1 = float(get_val(sheet, m_base.group(10)))
    lo1_b = float(get_val(sheet, m_base.group(11)))
    u_cls2 = float(get_val(sheet, m_base.group(12)))
    cum2 = float(get_val(sheet, m_base.group(13)))
    c_mid = float(get_val(sheet, m_base.group(14)))
    c_hi = float(get_val(sheet, m_base.group(15)))
    tail = m_base.group(16)

    if u_cr < p_cr:
        if u_cls1 < cum1:
            cr_add = lo1 + u_mag * (hi1 - lo1_b)
        elif u_cls2 < cum2:
            cr_add = c_mid
        else:
            cr_add = c_hi
    else:
        cr_add = 0.0

    r_add = 0.0
    if tail:
        parts = re.findall(r"\+IF\(([^<]+)<([^,]+),([^*]+)\*([^*]+)\*([^,]+),0\)", tail)
        reconstructed = "".join(f"+IF({a}<{b},{c}*{d}*{e},0)" for a, b, c, d, e in parts)
        if reconstructed != tail:
            raise ValueError(f"Unparsed risk tail in {ftxt}: {tail}")
        for u_rk_ref, p_rk_ref, d_ref, sc_ref, f_ref in parts:
            if float(get_val(sheet, u_rk_ref)) < float(get_val(sheet, p_rk_ref)):
                r_add += float(get_val(sheet, d_ref)) * float(get_val(sheet, sc_ref)) * float(get_val(sheet, f_ref))

    return round(base * (1.0 + cr_add) + r_add, 4)


def audit_subproject(idx: int) -> tuple[dict, int, list[str], int, bool]:
    sp = f"P-FNE-0{idx}"
    path = OUT_DIR / f"PRE-02_Simulasi_P0{idx}.xlsx"
    n_formulas, errors = audit_xml_portability(path)
    sheets, vals, forms = load_wb_maps(path)
    get_val = make_getter(vals)

    # 1. Parameter_Skenario!C6 == 1
    c6 = vals["Parameter_Skenario"].get((6, 3))
    if c6 != 1:
        errors.append(f"{sp}: Parameter_Skenario!C6={c6} (expected 1)")

    # 2. Cross-check Jadwal_dan_Resource S0 vs v2 ground truth
    v2_path = SRC_DIR / f"PRE-02_simulasi_rumus_P0{idx}_50iterasi.xlsx"
    wb_v2 = openpyxl.load_workbook(v2_path, data_only=True, read_only=True)
    v2_acts = []
    for r in wb_v2["Aktivitas"].iter_rows(min_row=4, values_only=True):
        if r[0] and r[1] and isinstance(r[2], (int, float)):
            v2_acts.append(r)
        elif v2_acts:
            break
    v2_rks = []
    for r in wb_v2["Risiko"].iter_rows(min_row=4, values_only=True):
        if r[0] and r[1] and isinstance(r[2], (int, float)):
            v2_rks.append(r)
        elif v2_rks:
            break
    wb_v2.close()

    n_act = len(v2_acts)
    n_rk = len(v2_rks)
    if n_act != EXPECTED_ACTS[idx]:
        errors.append(f"{sp}: n_act={n_act} != {EXPECTED_ACTS[idx]}")
    if n_rk != EXPECTED_RISKS[idx]:
        errors.append(f"{sp}: n_rk={n_rk} != {EXPECTED_RISKS[idx]}")

    ws_j = "Jadwal_dan_Resource"
    our_act_ids = set()
    sched_diffs = 0
    for k, vr in enumerate(v2_acts):
        rr = 4 + k
        oid = str(vals[ws_j].get((rr, 1), "")).strip()
        odur = float(vals[ws_j].get((rr, 3), -1))
        oend = float(vals[ws_j].get((rr, 7), -1))
        our_act_ids.add(oid)
        if oid != str(vr[0]).strip() or abs(odur - float(vr[2])) > 1e-6 or abs(oend - float(vr[5])) > 1e-6:
            sched_diffs += 1
            if sched_diffs <= 5:
                errors.append(f"{sp}: S0 diff row {rr}: v2=({vr[0]}, dur={vr[2]}, end={vr[5]}) vs our=({oid}, dur={odur}, end={oend})")
    t_plan = float(vals[ws_j][(5 + n_act, 7)])
    if abs(t_plan - EXPECTED_T[idx]) > 1e-6:
        errors.append(f"{sp}: T_plan={t_plan} != {EXPECTED_T[idx]}")

    # Check all risk targets exist in Jadwal_dan_Resource & counts match
    for k, vr in enumerate(v2_rks):
        rr = 4 + k
        rid = str(vals["Risiko"].get((rr, 1), "")).strip()
        tgt = str(vals["Risiko"].get((rr, 7), "")).strip()
        if rid != str(vr[0]).strip():
            errors.append(f"{sp}: Risiko row {rr} id={rid} != {vr[0]}")
        if tgt not in our_act_ids:
            errors.append(f"{sp}: Risiko {rid} target '{tgt}' not in Jadwal_dan_Resource")
    if int(vals["Risiko"].get((4 + n_rk + 1, 3), -1)) != n_rk:
        errors.append(f"{sp}: Risiko COUNTA mismatch")

    # 3. Parameter_Skenario formula evaluation
    for r in (10, 11, 12):
        exp = sum(float(vals["Parameter_Skenario"][(rr, 2)]) for rr in range(10, r + 1))
        got = float(vals["Parameter_Skenario"][(r, 5)])
        if abs(exp - got) > 1e-9:
            errors.append(f"{sp}: Par!E{r} exp={exp} got={got}")
    f_s0_avg = (float(vals["Parameter_Skenario"][(24, 6)]) + float(vals["Parameter_Skenario"][(24, 7)])) / 2.0
    for r in range(16, 21):
        f_txt = forms["Parameter_Skenario"][(r, 5)]
        if "AVERAGE($F$24:$G$24)" not in f_txt:
            errors.append(f"{sp}: Par!E{r} unexpected formula: {f_txt}")
        exp = float(vals["Parameter_Skenario"][(r, 3)]) * f_s0_avg
        got = float(vals["Parameter_Skenario"][(r, 5)])
        if abs(exp - got) > 1e-9:
            errors.append(f"{sp}: Par!E{r} exp={exp} got={got}")
    for (r, c), f_txt in forms["Parameter_Skenario"].items():
        if c == 9 and r >= 24:
            target_val = get_val("Parameter_Skenario", f_txt[1:])
            if not isinstance(target_val, (int, float)):
                errors.append(f"{sp}: Par!I{r} references non-numeric cell {f_txt}")
            elif abs(float(target_val) - float(vals["Parameter_Skenario"][(r, c)])) > 1e-6:
                errors.append(f"{sp}: Par!I{r} exp={target_val} got={vals['Parameter_Skenario'][(r, c)]}")

    # 4. Jadwal_dan_Resource formula evaluation
    for (r, c), f_txt in forms[ws_j].items():
        got = float(vals[ws_j][(r, c)])
        if f_txt.startswith("=SUM("):
            m = re.match(r"^=SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$", f_txt)
            c1, r1, c2, r2 = column_index_from_string(m.group(1)), int(m.group(2)), column_index_from_string(m.group(3)), int(m.group(4))
            exp = sum(float(vals[ws_j][(rr, cc)]) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1))
        elif f_txt.startswith("=MAX(") and ":" in f_txt:
            m = re.match(r"^=MAX\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$", f_txt)
            c1, r1, c2, r2 = column_index_from_string(m.group(1)), int(m.group(2)), column_index_from_string(m.group(3)), int(m.group(4))
            exp = max(float(vals[ws_j][(rr, cc)]) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1))
        elif f_txt.startswith("=MAX("):
            m = re.match(r"^=MAX\(([^)]+)\)\+(.+)$", f_txt)
            args = [float(a) if re.match(r"^\d+(\.\d+)?$", a) else float(get_val(ws_j, a)) for a in m.group(1).split(",")]
            dp = m.group(2)
            dv = float(get_val(ws_j, dp.split("*")[0])) * float(dp.split("*")[1]) if "*" in dp else float(get_val(ws_j, dp))
            exp = max(args) + dv
        else:
            dp = f_txt[1:]
            exp = float(get_val(ws_j, dp.split("*")[0])) * float(dp.split("*")[1]) if "*" in dp else float(get_val(ws_j, dp))
        if abs(exp - got) > 1e-6:
            errors.append(f"{sp}: {ws_j}!{get_column_letter(c)}{r} exp={exp} got={got}")

    # 5. Risiko formulas
    for r in range(4, 4 + n_rk):
        lvl = int(vals["Risiko"][(r, 4)])
        exp_e = float(vals["Parameter_Skenario"][(15 + lvl, 3)])
        if abs(exp_e - float(vals["Risiko"][(r, 5)])) > 1e-9:
            errors.append(f"{sp}: Risiko!E{r} mismatch")
        f_txt = forms["Risiko"][(r, 6)]
        if "AVERAGE(Parameter_Skenario!$F$24:$G$24)" not in f_txt:
            errors.append(f"{sp}: Risiko!F{r} unexpected formula: {f_txt}")
        if abs(exp_e * f_s0_avg - float(vals["Risiko"][(r, 6)])) > 1e-9:
            errors.append(f"{sp}: Risiko!F{r} mismatch")

    # 6. Bilangan_Acak bounds + row 2 links
    u_rk_start = 3 + 3 * n_act
    for k in range(n_rk):
        cc = u_rk_start + k
        f_txt = forms["Bilangan_Acak"][(2, cc)]
        exp = float(get_val("Bilangan_Acak", f_txt[1:]))
        if abs(exp - float(vals["Bilangan_Acak"][(2, cc)])) > 1e-9:
            errors.append(f"{sp}: Bilangan_Acak row2 col {cc} mismatch")
    for r in range(4, 104):
        for cc in range(1, u_rk_start + n_rk):
            uv = float(vals["Bilangan_Acak"][(r, cc)])
            if not (0.0 <= uv < 1.0):
                errors.append(f"{sp}: Bilangan_Acak!{get_column_letter(cc)}{r}={uv} out of [0,1)")

    # 7. Sim_* sheets: full rows B..J + independent Dur_*/Fin_* eval on rows 4, 53, 103
    sim_sheets = [s for s in sheets if s.startswith("Sim_")]
    b5_thr = float(vals["Parameter_Skenario"][(4, 3)])
    b10_thr = float(vals["Parameter_Skenario"][(5, 3)])
    for s in sim_sheets:
        for r in range(4, 104):
            f_b = forms[s][(r, 2)]
            mb = re.match(r"^=MAX\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$", f_b)
            fc1, fc2 = column_index_from_string(mb.group(1)), column_index_from_string(mb.group(3))
            exp_b = max(float(vals[s][(r, cc)]) for cc in range(fc1, fc2 + 1))
            got_b = float(vals[s][(r, 2)])
            if abs(exp_b - got_b) > 1e-6:
                errors.append(f"{sp}:{s}!B{r} exp={exp_b} got={got_b}")
            t_ref = forms[s][(r, 3)].split("-", 1)[1]
            t_val = float(get_val(s, t_ref))
            exp_c = got_b - t_val
            got_c = float(vals[s][(r, 3)])
            if abs(exp_c - got_c) > 1e-6:
                errors.append(f"{sp}:{s}!C{r} exp={exp_c} got={got_c}")
            exp_e = 1 if exp_c > b5_thr * t_val else 0
            exp_f = 1 if exp_c > b10_thr * t_val else 0
            exp_d = "Terlambat" if exp_e == 1 else "Tepat Waktu"
            if vals[s][(r, 4)] != exp_d or int(vals[s][(r, 5)]) != exp_e or int(vals[s][(r, 6)]) != exp_f:
                errors.append(f"{sp}:{s}!D/E/F{r} mismatch")

            mg = re.search(r"\$D\$(\d+)", forms[s][(r, 7)])
            pr = int(mg.group(1))
            cr_min = float(vals["Parameter_Skenario"][(pr, 4)])
            cr_max = float(vals["Parameter_Skenario"][(pr, 5)])
            f_min = float(vals["Parameter_Skenario"][(pr, 6)])
            f_max = float(vals["Parameter_Skenario"][(pr, 7)])
            exp_g = round(cr_min + float(vals["Bilangan_Acak"][(r, 1)]) * (cr_max - cr_min), 4)
            exp_h = round(f_min + float(vals["Bilangan_Acak"][(r, 2)]) * (f_max - f_min), 4)
            got_g = float(vals[s][(r, 7)])
            got_h = float(vals[s][(r, 8)])
            if abs(exp_g - got_g) > 1e-6 or not (cr_min - 1e-9 <= got_g <= cr_max + 1e-9):
                errors.append(f"{sp}:{s}!G{r} exp={exp_g} got={got_g} range=[{cr_min},{cr_max}]")
            if abs(exp_h - got_h) > 1e-6 or not (f_min - 1e-9 <= got_h <= f_max + 1e-9):
                errors.append(f"{sp}:{s}!H{r} exp={exp_h} got={got_h} range=[{f_min},{f_max}]")

            mi = re.match(r'^=COUNTIF\(Bilangan_Acak!([A-Z]+)(\d+):([A-Z]+)(\d+),"<"&G(\d+)\)$', forms[s][(r, 9)])
            ic1, ic2 = column_index_from_string(mi.group(1)), column_index_from_string(mi.group(3))
            exp_i = sum(1 for cc in range(ic1, ic2 + 1) if float(vals["Bilangan_Acak"][(r, cc)]) < got_g)
            if exp_i != int(vals[s][(r, 9)]):
                errors.append(f"{sp}:{s}!I{r} exp={exp_i} got={vals[s][(r, 9)]}")

            mj = re.match(r'^=SUMPRODUCT\(\(Bilangan_Acak!([A-Z]+)\d+:([A-Z]+)\d+<Bilangan_Acak!\$([A-Z]+)\$2:\$([A-Z]+)\$2\)\*1\)$', forms[s][(r, 10)])
            jc1, jc2 = column_index_from_string(mj.group(1)), column_index_from_string(mj.group(2))
            exp_j = sum(1 for cc in range(jc1, jc2 + 1) if float(vals["Bilangan_Acak"][(r, cc)]) < float(vals["Bilangan_Acak"][(2, cc)]))
            if exp_j != int(vals[s][(r, 10)]):
                errors.append(f"{sp}:{s}!J{r} exp={exp_j} got={vals[s][(r, 10)]}")

            if r in (4, 53, 103):
                for cc in range(11, 11 + n_act):
                    exp_d_val = eval_dur_formula(forms[s][(r, cc)], s, get_val)
                    got_d_val = float(vals[s][(r, cc)])
                    if abs(exp_d_val - got_d_val) > 1e-6:
                        errors.append(f"{sp}:{s}!{get_column_letter(cc)}{r} Dur exp={exp_d_val} got={got_d_val}")
                for cc in range(fc1, fc2 + 1):
                    ff = forms[s][(r, cc)]
                    if ff.startswith("=MAX("):
                        mf = re.match(r"^=MAX\(([^)]+)\)\+([A-Z]+\d+)$", ff)
                        args = [float(a) if re.match(r"^\d+(\.\d+)?$", a) else float(get_val(s, a)) for a in mf.group(1).split(",")]
                        exp_fin = max(args) + float(get_val(s, mf.group(2)))
                    else:
                        exp_fin = float(get_val(s, ff[1:]))
                    got_fin = float(vals[s][(r, cc)])
                    if abs(exp_fin - got_fin) > 1e-6:
                        errors.append(f"{sp}:{s}!{get_column_letter(cc)}{r} Fin exp={exp_fin} got={got_fin}")

    # 8. Hasil_dan_Perbandingan: Bagian A, B, C, D + B22 == M27
    ws_r = "Hasil_dan_Perbandingan"
    if forms[ws_r].get((10, 2)) != "=B9-B11":
        errors.append(f"{sp}: B10 formula={forms[ws_r].get((10, 2))} != '=B9-B11'")
    s0_fin = [float(vals["Sim_S0_Baseline"][(rr, 2)]) for rr in range(4, 104)]
    s0_del = [float(vals["Sim_S0_Baseline"][(rr, 3)]) for rr in range(4, 104)]
    s0_gt5 = [int(vals["Sim_S0_Baseline"][(rr, 5)]) for rr in range(4, 104)]
    s0_gt10 = [int(vals["Sim_S0_Baseline"][(rr, 6)]) for rr in range(4, 104)]
    exp_a = {
        6: t_plan,
        7: t_plan * (1.0 + b5_thr),
        8: t_plan * (1.0 + b10_thr),
        9: 100.0,
        10: float(100 - sum(s0_gt5)),
        11: float(sum(s0_gt5)),
        12: (100 - sum(s0_gt5)) / 100.0,
        13: sum(s0_gt5) / 100.0,
        14: math.sqrt((sum(s0_gt5) / 100.0) * (1.0 - sum(s0_gt5) / 100.0) / 100.0),
        15: sum(s0_gt10) / 100.0,
        16: statistics.mean(s0_fin),
        17: statistics.median(s0_fin),
        18: statistics.mean(s0_del),
        19: statistics.median(s0_del),
        20: min(s0_fin),
        21: max(s0_fin),
    }
    for rr, ev in exp_a.items():
        if abs(ev - float(vals[ws_r][(rr, 2)])) > 1e-6:
            errors.append(f"{sp}: Hasil!B{rr} exp={ev} got={vals[ws_r][(rr, 2)]}")

    # Bagian A histogram J6:K12
    a_cnts = []
    for k in range(6):
        rr = 6 + k
        lo = float(vals[ws_r][(rr, 8)])
        hi = float(vals[ws_r][(rr, 9)])
        ec = sum(1 for v in s0_fin if lo <= v < hi) if k < 5 else sum(1 for v in s0_fin if v >= lo)
        a_cnts.append(ec)
        if ec != int(vals[ws_r][(rr, 10)]) or abs(ec / 100.0 - float(vals[ws_r][(rr, 11)])) > 1e-9:
            errors.append(f"{sp}: Hasil!J/K{rr} exp={ec} got={vals[ws_r][(rr, 10)]}")
    if sum(a_cnts) != 100 or int(vals[ws_r][(12, 10)]) != 100:
        errors.append(f"{sp}: Hasil!J12 != 100")
    top_k = a_cnts.index(max(a_cnts))
    exp_b22 = f"{vals[ws_r][(6 + top_k, 7)]} hari ({round(a_cnts[top_k])}%)"
    b22 = str(vals[ws_r][(22, 2)])
    if b22 != exp_b22:
        errors.append(f"{sp}: Hasil!B22 exp='{exp_b22}' got='{b22}'")

    # Locate Bagian D
    d_hdr_r = next(rr for rr in range(40, 100) if vals[ws_r].get((rr, 1)) == "Rentang (hari)")
    d_bins = []
    for rr in range(d_hdr_r + 1, d_hdr_r + 60):
        lbl = vals[ws_r].get((rr, 1))
        if lbl == "Total":
            tot_r = rr
            break
        d_bins.append((rr, str(lbl), float(vals[ws_r][(rr, 2)]), float(vals[ws_r][(rr, 3)])))

    for si, sn in enumerate(sim_sheets):
        cc = 4 + si
        sv = [float(vals[sn][(rr, 2)]) for rr in range(4, 104)]
        c_sum = 0
        for bi, (rr, _, lo, hi) in enumerate(d_bins):
            ec = sum(1 for v in sv if lo <= v < hi) if bi < len(d_bins) - 1 else sum(1 for v in sv if v >= lo)
            c_sum += ec
            if ec != int(vals[ws_r][(rr, cc)]):
                errors.append(f"{sp}: BagianD!{get_column_letter(cc)}{rr} exp={ec} got={vals[ws_r][(rr, cc)]}")
        if c_sum != 100 or int(vals[ws_r][(tot_r, cc)]) != 100:
            errors.append(f"{sp}: BagianD total col {cc} != 100 (sum={c_sum})")

    # Bagian B
    s0_p5 = float(vals[ws_r][(27, 6)])
    b_rows = {}
    for rr in range(27, 45):
        code = vals[ws_r].get((rr, 1))
        if not code:
            break
        f_f = forms[ws_r][(rr, 6)]
        mf = re.match(r"^=AVERAGE\(([^!]+)!E4:E103\)$", f_f)
        sn = mf.group(1)
        f_m = forms[ws_r][(rr, 13)]
        mm = re.search(r"MATCH\(MAX\(([A-Z]+)\$", f_m)
        mcol_i = column_index_from_string(mm.group(1))
        dcnts = [int(vals[ws_r][(dr, mcol_i)]) for dr, _, _, _ in d_bins]
        top_di = dcnts.index(max(dcnts))
        exp_m = f"{d_bins[top_di][1]} hari ({round(dcnts[top_di])}%)"

        sv = [float(vals[sn][(r2, 2)]) for r2 in range(4, 104)]
        dv = [float(vals[sn][(r2, 3)]) for r2 in range(4, 104)]
        p5 = sum(int(vals[sn][(r2, 5)]) for r2 in range(4, 104)) / 100.0
        p10 = sum(int(vals[sn][(r2, 6)]) for r2 in range(4, 104)) / 100.0
        d_det = float(get_val(ws_r, forms[ws_r][(rr, 4)][1:]))
        for ci, ev in [(4, d_det), (5, 1.0 - p5), (6, p5), (7, p5 - s0_p5), (8, p10), (9, statistics.mean(sv)), (10, statistics.mean(dv)), (11, min(sv)), (12, max(sv))]:
            if abs(ev - float(vals[ws_r][(rr, ci)])) > 1e-6:
                errors.append(f"{sp}: Hasil!{get_column_letter(ci)}{rr} exp={ev} got={vals[ws_r][(rr, ci)]}")
        if str(vals[ws_r][(rr, 13)]) != exp_m:
            errors.append(f"{sp}: Hasil!M{rr} exp='{exp_m}' got='{vals[ws_r][(rr, 13)]}'")
        b_rows[str(code)] = {
            "det": float(vals[ws_r][(rr, 4)]),
            "p_on": float(vals[ws_r][(rr, 5)]),
            "p5": float(vals[ws_r][(rr, 6)]),
            "dp": float(vals[ws_r][(rr, 7)]),
            "p10": float(vals[ws_r][(rr, 8)]),
            "avg_s": float(vals[ws_r][(rr, 9)]),
            "avg_d": float(vals[ws_r][(rr, 10)]),
            "min_s": float(vals[ws_r][(rr, 11)]),
            "max_s": float(vals[ws_r][(rr, 12)]),
            "mode": str(vals[ws_r][(rr, 13)]),
        }

    m27 = b_rows["S0"]["mode"]
    mode_match = (b22 == m27)
    if not mode_match:
        errors.append(f"{sp}: B22='{b22}' != M27='{m27}'")

    # Bagian C (6 checks)
    lulus_cnt = 0
    for rr in range(29, 55):
        st = vals[ws_r].get((rr, 6))
        if st in ("LULUS", "GAGAL"):
            if st == "LULUS":
                lulus_cnt += 1
            else:
                errors.append(f"{sp}: Check row {rr} GAGAL")
    if lulus_cnt != 6:
        errors.append(f"{sp}: lulus_cnt={lulus_cnt} != 6")

    bundle = {"sp": sp, "t_plan": t_plan, "n_act": n_act, "n_rk": n_rk, "b22": b22, "m27": m27, "rows": b_rows}
    return bundle, n_formulas, errors, sched_diffs, mode_match


def audit_rekap(bundles: dict[str, dict]) -> tuple[int, list[str]]:
    path = OUT_DIR / "PRE-02_Rekap_8_Subproyek.xlsx"
    n_formulas, errors = audit_xml_portability(path)
    _, vals, forms = load_wb_maps(path)
    get_val = make_getter(vals)

    # Evaluate every formula in Rekap
    for s, fdict in forms.items():
        for (r, c), f_txt in fdict.items():
            got = float(vals[s][(r, c)])
            if f_txt.startswith("=SUM("):
                m = re.match(r"^=SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$", f_txt)
                c1, r1, c2, r2 = column_index_from_string(m.group(1)), int(m.group(2)), column_index_from_string(m.group(3)), int(m.group(4))
                exp = sum(float(vals[s][(rr, cc)]) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1))
            elif f_txt.startswith("=AVERAGE("):
                m = re.match(r"^=AVERAGE\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)$", f_txt)
                c1, r1, c2, r2 = column_index_from_string(m.group(1)), int(m.group(2)), column_index_from_string(m.group(3)), int(m.group(4))
                arr = [float(vals[s][(rr, cc)]) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1)]
                exp = sum(arr) / len(arr)
            elif f_txt.startswith("=1-"):
                exp = 1.0 - float(get_val(s, f_txt[3:]))
            elif re.match(r"^=([^/]+)/([^/]+)$", f_txt):
                a, b = f_txt[1:].split("/", 1)
                exp = float(get_val(s, a)) / float(get_val(s, b))
            elif re.match(r"^=([^+-]+)-([^+-]+)$", f_txt):
                a, b = f_txt[1:].split("-", 1)
                exp = float(get_val(s, a)) - float(get_val(s, b))
            else:
                exp = float(get_val(s, f_txt[1:]))
            if abs(exp - got) > 1e-6:
                errors.append(f"REKAP:{s}!{get_column_letter(c)}{r} f={f_txt} exp={exp} got={got}")

    # Cross-check Profil_8_Subproyek (8 rows)
    if "Profil_8_Subproyek" not in vals:
        errors.append("REKAP: missing sheet Profil_8_Subproyek")
    else:
        for idx in range(1, 9):
            sp = f"P-FNE-0{idx}"
            rr = 4 + idx
            b = bundles[sp]
            r = b["rows"]
            checks = [
                (1, sp),
                (4, b["n_act"]),
                (5, b["n_rk"]),
                (6, b["n_rk"] / b["n_act"]),
                (7, b["t_plan"]),
                (10, r["S0"]["p5"]),
                (11, r["CR_Tinggi"]["p5"] - r["CR_Rendah"]["p5"]),
                (12, r["Mit_Lemah"]["p5"] - r["Mit_Kuat"]["p5"]),
            ]
            for ci, ev in checks:
                gv = vals["Profil_8_Subproyek"].get((rr, ci))
                if isinstance(ev, str):
                    if str(gv) != ev:
                        errors.append(f"REKAP:Profil_8_Subproyek!{get_column_letter(ci)}{rr} exp='{ev}' got='{gv}'")
                elif gv is None or abs(float(ev) - float(gv)) > 1e-6:
                    errors.append(f"REKAP:Profil_8_Subproyek!{get_column_letter(ci)}{rr} exp={ev} got={gv}")

    # Cross-check Rekap_Baseline
    for idx in range(1, 9):
        sp = f"P-FNE-0{idx}"
        rr = 4 + idx
        b = bundles[sp]
        s0 = b["rows"]["S0"]
        checks = [
            (1, sp), (3, b["n_act"]), (4, b["n_rk"]), (5, b["t_plan"]),
            (6, s0["p_on"]), (7, s0["p5"]), (8, s0["p10"]), (9, s0["avg_s"]),
            (10, s0["avg_d"]), (11, f"{s0['min_s']:.2f} – {s0['max_s']:.2f}"), (12, s0["mode"]),
        ]
        for ci, ev in checks:
            gv = vals["Rekap_Baseline"][(rr, ci)]
            if isinstance(ev, str):
                if str(gv) != ev:
                    errors.append(f"REKAP:Rekap_Baseline!{get_column_letter(ci)}{rr} exp='{ev}' got='{gv}'")
            elif abs(float(ev) - float(gv)) > 1e-6:
                errors.append(f"REKAP:Rekap_Baseline!{get_column_letter(ci)}{rr} exp={ev} got={gv}")

    # Cross-check Matriks_Lengkap (66 rows)
    ml_count = 0
    for rr in range(2, 200):
        sp = vals["Matriks_Lengkap"].get((rr, 1))
        if not sp:
            break
        ml_count += 1
        code = str(vals["Matriks_Lengkap"][(rr, 2)])
        sr = bundles[str(sp)]["rows"][code]
        for ci, ev in [
            (9, bundles[str(sp)]["t_plan"]), (10, sr["det"]), (11, sr["p_on"]),
            (12, sr["p5"]), (13, sr["dp"]), (14, sr["p10"]),
            (15, sr["avg_s"]), (16, sr["avg_d"]), (17, sr["min_s"]), (18, sr["max_s"]), (19, sr["mode"]),
        ]:
            gv = vals["Matriks_Lengkap"][(rr, ci)]
            if isinstance(ev, str):
                if str(gv) != ev:
                    errors.append(f"REKAP:Matriks_Lengkap!{get_column_letter(ci)}{rr} exp='{ev}' got='{gv}'")
            elif abs(float(ev) - float(gv)) > 1e-6:
                errors.append(f"REKAP:Matriks_Lengkap!{get_column_letter(ci)}{rr} exp={ev} got={gv}")
    if ml_count != 66:
        errors.append(f"REKAP: Matriks_Lengkap row count={ml_count} != 66")

    # Cross-check Pengaruh_Resource + mini-table P-FNE-01
    for rr in range(5, 80):
        sp = vals["Pengaruh_Resource"].get((rr, 1))
        if not sp or not str(sp).startswith("P-FNE-"):
            break
        code = str(vals["Pengaruh_Resource"][(rr, 3)])
        sr = bundles[str(sp)]["rows"][code]
        for ci, ev in [(5, sr["det"]), (6, sr["p_on"]), (7, sr["p5"]), (8, sr["dp"]), (9, sr["p10"]), (10, sr["avg_s"]), (11, sr["avg_d"])]:
            if abs(float(ev) - float(vals["Pengaruh_Resource"][(rr, ci)])) > 1e-6:
                errors.append(f"REKAP:Pengaruh_Resource!{get_column_letter(ci)}{rr} mismatch")

    p1 = bundles["P-FNE-01"]["rows"]
    mini_hdr = next(rr for rr in range(25, 80) if vals["Pengaruh_Resource"].get((rr, 1)) == "Jumlah Orang")
    for k, (dk, bk) in enumerate([("R1_DevOps1", "R2_Backend1"), ("R1_DevOps2", "R2_Backend2"), ("S0", "S0")]):
        rr = mini_hdr + 1 + k
        if abs(float(vals["Pengaruh_Resource"][(rr, 2)]) - p1[dk]["p5"]) > 1e-6:
            errors.append(f"REKAP:Pengaruh_Resource mini DevOps row {rr} mismatch")
        if abs(float(vals["Pengaruh_Resource"][(rr, 3)]) - p1[bk]["p5"]) > 1e-6:
            errors.append(f"REKAP:Pengaruh_Resource mini Backend row {rr} mismatch")

    # Cross-check Pengaruh_CR_dan_Risiko + row 14 avg
    for idx in range(1, 9):
        sp = f"P-FNE-0{idx}"
        rr = 4 + idx
        r = bundles[sp]["rows"]
        for ci, ev in [
            (2, r["CR_Rendah"]["p5"]), (3, r["S0"]["p5"]), (4, r["CR_Tinggi"]["p5"]),
            (5, r["CR_Tinggi"]["p5"] - r["CR_Rendah"]["p5"]),
            (6, r["Mit_Kuat"]["p5"]), (7, r["Mit_Lemah"]["p5"]),
            (8, r["Mit_Lemah"]["p5"] - r["Mit_Kuat"]["p5"]),
        ]:
            if abs(float(ev) - float(vals["Pengaruh_CR_dan_Risiko"][(rr, ci)])) > 1e-6:
                errors.append(f"REKAP:Pengaruh_CR_dan_Risiko!{get_column_letter(ci)}{rr} mismatch")
    if "Rata-rata 8 Subproyek" != str(vals["Pengaruh_CR_dan_Risiko"].get((14, 1), "")):
        errors.append("REKAP:Pengaruh_CR_dan_Risiko!A14 missing average label")

    return n_formulas, errors


def load_paper_benchmark() -> dict[str, tuple[float, float, float]]:
    wbp = openpyxl.load_workbook(SRC_DIR / "PRE-02_sesuai_paper.xlsx", data_only=True, read_only=True)
    ws = wbp["Dataset"]
    hdr = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    i_sp, i_tm, i_d, i_p5 = hdr.index("Subproyek"), hdr.index("Titik_Monitoring"), hdr.index("Keterlambatan_Akhir_Hari"), hdr.index("Telat_Lebih_5_Persen")
    acc = defaultdict(list)
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[i_sp] and r[i_tm] == 0.25:
            acc[str(r[i_sp])].append((float(r[i_p5]), float(r[i_d])))
    wbp.close()
    res = {}
    for sp, lst in acc.items():
        res[sp] = (EXPECTED_T[int(sp[-1])], sum(x[0] for x in lst) / len(lst), sum(x[1] for x in lst) / len(lst))
    return res


def main():
    total_formulas = 0
    total_errors: list[str] = []
    total_sched_diffs = 0
    mode_matches = 0
    bundles: dict[str, dict] = {}

    print("=== AUDIT INDEPENDEN 8 WORKBOOK SIMULASI PRE-02 ===")
    for idx in range(1, 9):
        b, nf, errs, sdiffs, mm = audit_subproject(idx)
        bundles[b["sp"]] = b
        total_formulas += nf
        total_errors.extend(errs)
        total_sched_diffs += sdiffs
        if mm:
            mode_matches += 1
        s0 = b["rows"]["S0"]
        print(
            f"  [{b['sp']}] formulas={nf:7,} | T={b['t_plan']:.0f} | Akt={b['n_act']:3d} | Rk={b['n_rk']:2d} | "
            f"S0={s0['p5']*100:5.1f}% (+{s0['avg_d']:5.2f}h) | B22==M27:{mm} ('{b['m27']}') | sdiff={sdiffs} | errs={len(errs)}"
        )

    nf_rk, errs_rk = audit_rekap(bundles)
    total_formulas += nf_rk
    total_errors.extend(errs_rk)
    rekap_kb = (OUT_DIR / "PRE-02_Rekap_8_Subproyek.xlsx").stat().st_size / 1024.0
    print(f"  [REKAP]    formulas={nf_rk:7,} | size={rekap_kb:.1f} KB | errs={len(errs_rk)}")

    paper = load_paper_benchmark()
    print("\n=== PERBANDINGAN BASELINE S0 (100 iter) vs PRE-02_sesuai_paper.xlsx (1.000 iter) ===")
    print("  Subproyek |  T  | S0 P(>5%T) | Paper P(>5%T) | ΔP     | S0 AvgDel | Paper AvgDel | ΔDel")
    for idx in range(1, 9):
        sp = f"P-FNE-0{idx}"
        s0 = bundles[sp]["rows"]["S0"]
        pt, pp, pd = paper[sp]
        print(
            f"  {sp}  | {pt:3.0f} |   {s0['p5']*100:5.1f}%   |     {pp*100:5.1f}%    | {(s0['p5']-pp)*100:+5.1f}% |  {s0['avg_d']:6.2f} h |    {pd:6.2f} h  | {s0['avg_d']-pd:+5.2f}h"
        )

    print("\n=== RINGKASAN AUDIT ===")
    print(f"  Total formulas audited : {total_formulas:,}")
    print(f"  Schedule diffs vs v2   : {total_sched_diffs} / 337 aktivitas")
    print(f"  Modus B22 == M27       : {mode_matches} / 8 subproyek")
    print(f"  TOTAL ERRORS           : {len(total_errors)}")
    if total_errors:
        print("\nERROR DETAILS (first 30):")
        for e in total_errors[:30]:
            print("  -", e)
        sys.exit(1)


if __name__ == "__main__":
    main()
