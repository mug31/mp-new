#!/usr/bin/env python3
"""Generator untuk membangun PRE-02_Simulasi_Utama.xlsx (1 file utama, 13 sheet, P-FNE-01).

Membaca data aktivitas, personel, dan risiko P-FNE-01 dari arsip v2,
membangun workbook 100% rumus hidup (kompatibel Excel, LibreOffice, Google Sheets),
dan mengisi nilai cache (<v>) serta fullCalcOnLoad="1" melalui pasca-proses XML.
"""

from __future__ import annotations

import math
import os
import random
import statistics
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
SRC_XLSX = (
    ROOT
    / "spreadsheet"
    / "arsip_lama"
    / "versi_v2_rumus"
    / "PRE-02_simulasi_rumus_P01_50iterasi.xlsx"
)
OUT_XLSX = ROOT / "spreadsheet" / "PRE-02_Simulasi_Utama.xlsx"

N_ITER = 100
RANDOM_SEED = 2026

# Pemetaan domain 1-ke-1: 17 risiko PMP-01 -> aktivitas terdampak di P-FNE-01
RISK_TARGET_MAP = {
    "R-001": "A34",  # Kompleksitas integrasi microservices -> Integration Testing
    "R-002": "A16",  # Performa audit log menurun -> Audit Trail Implementation
    "R-003": "A08",  # Security vulnerability IAM -> RBAC & Permission
    "R-004": "A12",  # Data migration quality issue -> CRUD Operations
    "R-005": "A02",  # Teknologi stack tidak mature -> Kubernetes Cluster Setup
    "R-006": "A09",  # Team turnover -> SSO Implementation
    "R-007": "A07",  # Kesulitan rekrut security -> MFA Implementation
    "R-008": "A11",  # Overload tim -> Schema Design (24 entities)
    "R-010": "A20",  # Integration with legacy complex -> Gateway Setup
    "R-013": "A37",  # UAT gagal -> UAT
    "R-014": "A35",  # Performance NFR tidak tercapai -> Performance Testing
    "R-015": "A36",  # Data breach -> Security Testing
    "R-016": "A18",  # Compliance failure -> Security Logging
    "R-017": "A21",  # Vulnerabilities in third-party libraries -> Routing & Rate Limit
    "R-018": "A24",  # Third-party API downtime -> Kafka Setup
    "R-019": "A01",  # Cloud provider outage -> Environment Provisioning (IaC)
    "R-020": "A23",  # Perubahan regulasi -> Documentation
}

IMPACT_SCALE = {
    1: (0.005, "Very Low (< 1%)"),
    2: (0.030, "Low (1–5%)"),
    3: (0.075, "Medium (5–10%)"),
    4: (0.150, "High (10–20%)"),
    5: (0.250, "Very High (> 20%)"),
}

CR_CLASSES = [
    ("rendah", 0.60, 0.10, 0.20),
    ("sedang", 0.30, 0.30, 0.30),
    ("tinggi", 0.10, 0.50, 0.50),
]

SCENARIOS = [
    {
        "code": "S0",
        "sheet": "Sim_S0_Baseline",
        "name": "Baseline (Normal)",
        "x_desc": "Resource penuh PMP-01, CR 10%, mitigasi f=0,4",
        "p_cr": 0.10,
        "f_mit": 0.40,
        "cap_key": "base",
        "cap_label": "Penuh (PMP-01: 16 org)",
    },
    {
        "code": "S1a",
        "sheet": "Sim_S1a_DevOps1",
        "name": "Resource Ketat: DevOps=1",
        "x_desc": "DevOps dibatasi 1 orang, CR 10%, f=0,4",
        "p_cr": 0.10,
        "f_mit": 0.40,
        "cap_key": "s1a",
        "cap_label": "DevOps=1 (14 org)",
    },
    {
        "code": "S1b",
        "sheet": "Sim_S1b_Backend1",
        "name": "Resource Sangat Ketat: Backend=1",
        "x_desc": "Backend dibatasi 1 orang, CR 10%, f=0,4",
        "p_cr": 0.10,
        "f_mit": 0.40,
        "cap_key": "s1b",
        "cap_label": "Backend=1 (12 org)",
    },
    {
        "code": "S2a",
        "sheet": "Sim_S2a_CR_5pct",
        "name": "Change Control Ketat: CR=5%",
        "x_desc": "Peluang CR ditekan ke 5%, resource penuh, f=0,4",
        "p_cr": 0.05,
        "f_mit": 0.40,
        "cap_key": "base",
        "cap_label": "Penuh (PMP-01: 16 org)",
    },
    {
        "code": "S2b",
        "sheet": "Sim_S2b_CR_25pct",
        "name": "Perubahan Tinggi: CR=25%",
        "x_desc": "Peluang CR naik ke 25%, resource penuh, f=0,4",
        "p_cr": 0.25,
        "f_mit": 0.40,
        "cap_key": "base",
        "cap_label": "Penuh (PMP-01: 16 org)",
    },
    {
        "code": "S3a",
        "sheet": "Sim_S3a_Mitigasi_Kuat",
        "name": "Mitigasi Risiko Kuat: f=0,2",
        "x_desc": "Dampak risiko ditekan ke 20% (f=0,2), resource penuh, CR 10%",
        "p_cr": 0.10,
        "f_mit": 0.20,
        "cap_key": "base",
        "cap_label": "Penuh (PMP-01: 16 org)",
    },
    {
        "code": "S3b",
        "sheet": "Sim_S3b_Tanpa_Mitigasi",
        "name": "Tanpa Mitigasi Risiko: f=1,0",
        "x_desc": "Dampak risiko penuh 100% (f=1,0), resource penuh, CR 10%",
        "p_cr": 0.10,
        "f_mit": 1.00,
        "cap_key": "base",
        "cap_label": "Penuh (PMP-01: 16 org)",
    },
]

# Histogram intervals (width 3 days) for Baseline S0
HIST_BINS = [
    ("131–134", 131.0, 134.0),
    ("134–137", 134.0, 137.0),
    ("137–140", 137.0, 140.0),
    ("140–143", 140.0, 143.0),
    ("143–146", 143.0, 146.0),
    ("> 146", 146.0, 1e9),
]

# Palette (clean, soft, spreadsheet-friendly ala Data_Stok_Kambing_Acak)
C_TITLE = "1F4E79"
C_SUB = "4A607A"
C_HDR = "D9E1F2"
C_HDR_ALT = "E2EFDA"
C_HDR_WARN = "FCE4D6"
C_INPUT = "FFF2CC"
C_SOFT = "F2F5F9"
C_OK = "E2EFDA"
C_OK_TXT = "274E13"
C_BAD = "F4CCCC"
C_BAD_TXT = "990000"
C_RAND = "EDE7F6"
C_BORDER = "BFBFBF"

THIN_SIDE = Side(border_style="thin", color=C_BORDER)
MED_BOTTOM = Side(border_style="medium", color=C_TITLE)
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_HDR = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=MED_BOTTOM)

FONT_NAME = "Calibri"
F_TITLE = Font(name=FONT_NAME, size=14, bold=True, color=C_TITLE)
F_SUB = Font(name=FONT_NAME, size=10, italic=True, color=C_SUB)
F_SEC = Font(name=FONT_NAME, size=11, bold=True, color=C_TITLE)
F_HDR = Font(name=FONT_NAME, size=10, bold=True, color="111111")
F_BODY = Font(name=FONT_NAME, size=10, color="111111")
F_BOLD = Font(name=FONT_NAME, size=10, bold=True, color="111111")
F_SMALL = Font(name=FONT_NAME, size=9, italic=True, color="555555")
F_LINK = Font(name=FONT_NAME, size=10, color="0563C1", underline="single")
F_OK = Font(name=FONT_NAME, size=10, bold=True, color=C_OK_TXT)
F_BAD = Font(name=FONT_NAME, size=10, bold=True, color=C_BAD_TXT)

FILL_HDR = PatternFill("solid", fgColor=C_HDR)
FILL_HDR_ALT = PatternFill("solid", fgColor=C_HDR_ALT)
FILL_HDR_WARN = PatternFill("solid", fgColor=C_HDR_WARN)
FILL_INPUT = PatternFill("solid", fgColor=C_INPUT)
FILL_SOFT = PatternFill("solid", fgColor=C_SOFT)
FILL_OK = PatternFill("solid", fgColor=C_OK)
FILL_BAD = PatternFill("solid", fgColor=C_BAD)
FILL_RAND = PatternFill("solid", fgColor=C_RAND)

AL_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
AL_LEFT_NOWRAP = Alignment(horizontal="left", vertical="center")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right", vertical="center")


def load_p01_source(path: Path):
    """Baca 40 aktivitas, 16 personel, dan 17 risiko dari arsip v2 P01."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws_akt = wb["Aktivitas"]
    activities = []
    for row in ws_akt.iter_rows(min_row=4, max_row=43, values_only=True):
        aid = str(row[0]).strip()
        name = str(row[1]).strip()
        dur = float(row[2])
        pred_raw = str(row[3]).strip() if row[3] else ""
        preds = [p.strip() for p in pred_raw.split(";") if p.strip()]
        res_str = str(row[6]).strip()
        role = res_str.split(":")[0].strip()
        activities.append(
            {
                "id": aid,
                "name": name,
                "dur": int(dur) if dur.is_integer() else dur,
                "preds": preds,
                "pred_str": ";".join(preds) if preds else "-",
                "res_str": res_str,
                "role": role,
            }
        )

    ws_res = wb["Resource"]
    resources = []
    for row in ws_res.iter_rows(min_row=4, max_row=19, values_only=True):
        resources.append(
            {
                "person": str(row[0]).strip(),
                "role": str(row[1]).strip(),
                "start_day": int(row[2]),
                "end_day": int(row[3]) if row[3] not in (None, "") else None,
                "source": str(row[4]).strip(),
            }
        )

    ws_ris = wb["Risiko"]
    risks = []
    for row in ws_ris.iter_rows(min_row=4, max_row=20, values_only=True):
        rid = str(row[0]).strip()
        risks.append(
            {
                "id": rid,
                "name": str(row[1]).strip(),
                "prob": float(row[2]),
                "level": int(row[3]),
                "source": str(row[5]).strip(),
                "target": RISK_TARGET_MAP[rid],
            }
        )
    wb.close()

    assert len(activities) == 40, f"Expected 40 activities, got {len(activities)}"
    assert len(resources) == 16, f"Expected 16 resources, got {len(resources)}"
    assert len(risks) == 17, f"Expected 17 risks, got {len(risks)}"
    assert len(set(r["target"] for r in risks)) == 17, "Risk targets must be unique"
    return activities, resources, risks


def compute_fcfs_schedule(activities, resources, cap_map: dict[str, int]):
    """Hitung jadwal FCFS deterministik dan rantai menunggu orang per konfigurasi role."""
    by_role: dict[str, list[dict]] = {}
    for res in resources:
        by_role.setdefault(res["role"], []).append(res)

    slots: dict[str, list[list]] = {}
    active_people: set[str] = set()
    for role, lst in by_role.items():
        k = cap_map.get(role, len(lst))
        chosen = lst[:k]
        slots[role] = [[r["person"], r["start_day"], r["start_day"] - 1, None] for r in chosen]
        for r in chosen:
            active_people.add(r["person"])

    fin: dict[str, float] = {}
    plan: dict[str, dict] = {}
    remaining = list(activities)
    while remaining:
        ready = [a for a in remaining if all(p in fin for p in a["preds"])]
        if not ready:
            raise RuntimeError("Cyclic dependency detected in activities")
        ready.sort(key=lambda a: (max((fin[p] for p in a["preds"]), default=0) + 1, a["id"]))
        a = ready[0]
        rd = max((fin[p] for p in a["preds"]), default=0) + 1
        rs = slots[a["role"]]
        best_idx = min(range(len(rs)), key=lambda i: (max(rd, rs[i][2] + 1), i))
        p_name, p_join, p_free, p_last = rs[best_idx]
        start = max(rd, p_free + 1)
        end = start + a["dur"] - 1
        wait_act = p_last if (p_last is not None and p_last not in a["preds"]) else None
        fin[a["id"]] = end
        plan[a["id"]] = {
            "person": p_name,
            "wait_act": wait_act,
            "join_day": p_join,
            "start": start,
            "end": end,
        }
        rs[best_idx][2] = end
        rs[best_idx][3] = a["id"]
        remaining.remove(a)

    return max(fin.values()), plan, active_people


def style_range_row(ws, row_idx, c_start, c_end, font=F_BODY, fill=None, border=BORDER_CELL, align=None):
    for c in range(c_start, c_end + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = font
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        if align is not None:
            cell.alignment = align


def compute_excel_model(activities, risks, plans, rng_data, p_cr_thresh=0.05, p_esc_thresh=0.10):
    """Evaluasi eksak Python atas seluruh formula workbook untuk mengisi nilai cache <v>."""
    act_idx = {a["id"]: i for i, a in enumerate(activities)}
    risk_by_target = {r["target"]: (k, r) for k, r in enumerate(risks)}
    t_plan = max(plans["base"][a["id"]]["end"] for a in activities)

    sim_results = {}
    for sc in SCENARIOS:
        code = sc["code"]
        p_cr = sc["p_cr"]
        f_mit = sc["f_mit"]
        plan = plans[sc["cap_key"]]
        t_det = max(plan[a["id"]]["end"] for a in activities)

        rows = []
        for it in range(N_ITER):
            durs = []
            n_cr = 0
            for j, a in enumerate(activities):
                u_cr = rng_data["u_cr"][it][j]
                u_cls = rng_data["u_cls"][it][j]
                u_mag = rng_data["u_mag"][it][j]
                if u_cr < p_cr:
                    n_cr += 1
                    if u_cls < 0.60:
                        add_pct = 0.10 + u_mag * 0.10
                    elif u_cls < 0.90:
                        add_pct = 0.30
                    else:
                        add_pct = 0.50
                else:
                    add_pct = 0.0
                r_add = 0.0
                if a["id"] in risk_by_target:
                    rk, rinfo = risk_by_target[a["id"]]
                    if rng_data["u_risk"][it][rk] < rinfo["prob"]:
                        scale = IMPACT_SCALE[rinfo["level"]][0]
                        r_add = a["dur"] * scale * f_mit
                durs.append(round(a["dur"] * (1.0 + add_pct) + r_add, 4))

            n_risk = sum(
                1 for rk, rinfo in enumerate(risks) if rng_data["u_risk"][it][rk] < rinfo["prob"]
            )

            # Hitung selesai aktual mengikuti urutan ID (pastikan semua deps sudah dihitung)
            fins = [0.0] * len(activities)
            done = set()
            while len(done) < len(activities):
                progressed = False
                for j, a in enumerate(activities):
                    if j in done:
                        continue
                    info = plan[a["id"]]
                    deps = list(a["preds"]) + ([info["wait_act"]] if info["wait_act"] else [])
                    if all(act_idx[d] in done for d in deps):
                        if not deps and info["join_day"] <= 1:
                            s_fin = durs[j]
                        else:
                            cand = [fins[act_idx[d]] for d in deps]
                            if info["join_day"] > 1:
                                cand.append(info["join_day"] - 1)
                            s_fin = max(cand) + durs[j]
                        fins[j] = s_fin
                        done.add(j)
                        progressed = True
                if not progressed:
                    raise RuntimeError(f"Dependency cycle in scenario {code}")

            selesai = max(fins)
            delay = selesai - t_plan
            is_gt5 = 1 if delay > p_cr_thresh * t_plan else 0
            is_gt10 = 1 if delay > p_esc_thresh * t_plan else 0
            is_gt0 = 1 if delay > 0 else 0
            status = "Terlambat" if is_gt5 == 1 else "Tepat Waktu"
            rows.append(
                {
                    "iter": it + 1,
                    "selesai": selesai,
                    "delay": delay,
                    "status": status,
                    "gt5": is_gt5,
                    "gt10": is_gt10,
                    "gt0": is_gt0,
                    "n_cr": n_cr,
                    "n_risk": n_risk,
                    "durs": durs,
                    "fins": fins,
                }
            )

        selesai_vals = [r["selesai"] for r in rows]
        delay_vals = [r["delay"] for r in rows]
        cnt_late5 = sum(r["gt5"] for r in rows)
        cnt_late10 = sum(r["gt10"] for r in rows)
        cnt_ontime = N_ITER - cnt_late5
        p_late5 = cnt_late5 / N_ITER
        p_late10 = cnt_late10 / N_ITER
        p_ontime = cnt_ontime / N_ITER
        se_p5 = math.sqrt(p_late5 * (1.0 - p_late5) / N_ITER)

        # Modus 3-hari selaras dengan anchor histogram Baseline T = 131
        bins_all = {}
        for v in selesai_vals:
            b = int(t_plan + math.floor((v - t_plan) / 3.0) * 3)
            bins_all[b] = bins_all.get(b, 0) + 1
        top_b = min((b for b, c in bins_all.items() if c == max(bins_all.values())))
        mode_str = f"{top_b}–{top_b + 3} hari ({bins_all[top_b]}%)"

        sim_results[code] = {
            "t_det": t_det,
            "rows": rows,
            "cnt_ontime": cnt_ontime,
            "cnt_late5": cnt_late5,
            "cnt_late10": cnt_late10,
            "p_ontime": p_ontime,
            "p_late5": p_late5,
            "p_late10": p_late10,
            "se_p5": se_p5,
            "avg_selesai": statistics.mean(selesai_vals),
            "med_selesai": statistics.median(selesai_vals),
            "avg_delay": statistics.mean(delay_vals),
            "med_delay": statistics.median(delay_vals),
            "min_selesai": min(selesai_vals),
            "max_selesai": max(selesai_vals),
            "mode_str": mode_str,
            "mode_count": bins_all[top_b],
        }

    # Histogram baseline S0
    s0_vals = [r["selesai"] for r in sim_results["S0"]["rows"]]
    hist = []
    for idx, (lbl, lo, hi) in enumerate(HIST_BINS):
        if idx == 0:
            cnt = sum(1 for v in s0_vals if lo <= v < hi)
        elif idx == len(HIST_BINS) - 1:
            cnt = sum(1 for v in s0_vals if v >= lo)
        else:
            cnt = sum(1 for v in s0_vals if lo <= v < hi)
        hist.append((lbl, lo, hi, cnt, cnt / N_ITER))

    return t_plan, sim_results, hist


def inject_cached_values(xlsx_path: Path, cache_map: dict[str, dict[str, tuple[str | None, str]]]):
    """Pasca-proses XML: isi fullCalcOnLoad='1' dan <v> untuk setiap sel formula tanpa mengubah <f>."""
    ET.register_namespace("", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

    tmp_path = xlsx_path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}

        # Map sheet zip path -> sheet name
        target_to_name = {}
        for sh in wb_xml.findall(f".//{NS_MAIN}sheet"):
            name = sh.attrib["name"]
            rid = sh.attrib[f"{NS_REL}id"]
            tgt = rid_to_target[rid].lstrip("/")
            if not tgt.startswith("xl/"):
                tgt = "xl/" + tgt
            target_to_name[tgt] = name

        # Set fullCalcOnLoad="1"
        calc_pr = wb_xml.find(f"{NS_MAIN}calcPr")
        if calc_pr is None:
            calc_pr = ET.SubElement(wb_xml, f"{NS_MAIN}calcPr")
        calc_pr.attrib["fullCalcOnLoad"] = "1"
        new_wb_bytes = ET.tostring(wb_xml, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "xl/workbook.xml":
                    zout.writestr(item, new_wb_bytes)
                elif item.filename in target_to_name and target_to_name[item.filename] in cache_map:
                    sname = target_to_name[item.filename]
                    scache = cache_map[sname]
                    sroot = ET.fromstring(data)
                    for c in sroot.findall(f".//{NS_MAIN}sheetData/{NS_MAIN}row/{NS_MAIN}c"):
                        ref = c.attrib.get("r", "")
                        if ref in scache:
                            ctype, val_str = scache[ref]
                            if ctype == "str":
                                c.attrib["t"] = "str"
                            elif "t" in c.attrib:
                                del c.attrib["t"]
                            v_el = c.find(f"{NS_MAIN}v")
                            if v_el is None:
                                v_el = ET.SubElement(c, f"{NS_MAIN}v")
                            v_el.text = val_str
                    zout.writestr(item, ET.tostring(sroot, encoding="utf-8", xml_declaration=True))
                else:
                    zout.writestr(item, data)

    os.replace(tmp_path, xlsx_path)


def build_workbook():
    activities, resources, risks = load_p01_source(SRC_XLSX)

    cap_configs = {
        "base": {},
        "s1a": {"DevOps": 1},
        "s1b": {"Backend": 1},
    }
    plans = {}
    t_dets = {}
    active_sets = {}
    for key, cmap in cap_configs.items():
        t_det, plan, aset = compute_fcfs_schedule(activities, resources, cmap)
        plans[key] = plan
        t_dets[key] = t_det
        active_sets[key] = aset

    assert t_dets["base"] == 131, f"Expected base T=131, got {t_dets['base']}"
    assert t_dets["s1a"] == 136, f"Expected S1a T=136, got {t_dets['s1a']}"
    assert t_dets["s1b"] == 171, f"Expected S1b T=171, got {t_dets['s1b']}"

    # Generate Common Random Numbers (100 iterasi x 137 kolom)
    rng = random.Random(RANDOM_SEED)
    rng_data = {
        "u_cr": [[round(rng.random(), 8) for _ in range(40)] for _ in range(N_ITER)],
        "u_cls": [[round(rng.random(), 8) for _ in range(40)] for _ in range(N_ITER)],
        "u_mag": [[round(rng.random(), 8) for _ in range(40)] for _ in range(N_ITER)],
        "u_risk": [[round(rng.random(), 8) for _ in range(17)] for _ in range(N_ITER)],
    }

    t_plan, sim_results, hist_data = compute_excel_model(activities, risks, plans, rng_data)
    act_idx = {a["id"]: i for i, a in enumerate(activities)}
    risk_by_target = {r["target"]: (k, r) for k, r in enumerate(risks)}

    wb = openpyxl.Workbook()
    cache_map: dict[str, dict[str, tuple[str | None, str]]] = {}

    def record_cache(sheet_name: str, coord: str, val):
        if isinstance(val, str):
            cache_map.setdefault(sheet_name, {})[coord] = ("str", val)
        elif isinstance(val, bool):
            cache_map.setdefault(sheet_name, {})[coord] = (None, "1" if val else "0")
        elif isinstance(val, int):
            cache_map.setdefault(sheet_name, {})[coord] = (None, str(val))
        else:
            cache_map.setdefault(sheet_name, {})[coord] = (None, repr(float(val)))

    # =========================================================================
    # SHEET 1: README
    # =========================================================================
    ws_rm = wb.active
    ws_rm.title = "README"
    ws_rm.views.sheetView[0].showGridLines = True

    ws_rm["A1"] = "PRE-02 — Simulasi Probabilitas Keterlambatan Proyek (1 File Utama: P-FNE-01)"
    ws_rm["A1"].font = F_TITLE
    ws_rm.merge_cells("A1:D1")
    ws_rm.row_dimensions[1].height = 28

    ws_rm["A2"] = (
        "Subproyek pilot: P-FNE-01 (Foundation & Core Platform, Super ERP Farm Nation Enterprise) — "
        "40 aktivitas, 16 personel tim, 17 risiko PMP-01, patokan jadwal rencana T = 131 hari kerja."
    )
    ws_rm["A2"].font = F_SUB
    ws_rm.merge_cells("A2:D2")
    ws_rm.row_dimensions[2].height = 22

    rm_rows = [
        ("A. Alur Eksperimen (Arahan Pak Yaqin, Bimbingan 17 Des 2026)", None),
        ("1. Patokan Utama", "Jadwal rencana awal P-FNE-01 dengan batasan multi sumber daya PMP-01: T = 131 hari kerja."),
        ("2. Simulasi Baseline (S0)", "Jadwal dijalankan 100 iterasi (100 universe) pada kondisi normal (CR 10%, mitigasi f=0,4, 16 orang) tanpa intervensi tambahan. Menghasilkan % tepat waktu vs % terlambat, keparahan hari telat, batas bawah–atas, dan rentang modus."),
        ("3. Perlakuan / Intervensi (X)", "Variabel bebas disetel menjadi 6 skenario pembanding: S1a (DevOps=1), S1b (Backend=1), S2a (CR=5%), S2b (CR=25%), S3a (mitigasi risiko kuat f=0,2), dan S3b (tanpa mitigasi f=1,0)."),
        ("4. Perbandingan Akhir (X → Y)", "Seluruh 7 skenario dibandingkan berdampingan pada sheet Hasil_dan_Perbandingan menggunakan Common Random Numbers (100 universe bilangan acak yang sama) agar perbandingan adil."),
        ("B. Definisi Ambang Batas Keterlambatan", None),
        ("Batas Utama (PMP-01)", "Terlambat jika selesai > T + 5% T = 137,55 hari (keterlambatan > 6,55 hari). Sesuai kebijakan Change Control PMP-01: perubahan jadwal > 5% perlu persetujuan Sponsor."),
        ("Batas Eskalasi (PMP-01)", "Eskalasi jika selesai > T + 10% T = 144,10 hari (keterlambatan > 13,10 hari). Sesuai aturan eskalasi PMP-01."),
        ("Catatan P(telat > 0 hari)", "Karena gangguan CR dan risiko bersifat menambah durasi (≥ 0), hampir semua iterasi selesai > 131 hari. Oleh karena itu indikator utama yang bermakna adalah ambang > 5% T dan > 10% T."),
        ("C. Cara Menggunakan File Ini", None),
        ("Membaca Hasil", "Buka langsung sheet Hasil_dan_Perbandingan untuk melihat laporan Baseline lengkap, tabel perbandingan 7 skenario, 2 grafik batang, dan 6 pemeriksaan otomatis LULUS/GAGAL."),
        ("Mengubah Parameter", "Sel berwarna KUNING di sheet Parameter_Skenario boleh diubah (batas toleransi, peluang CR, faktor mitigasi risiko f). Semua angka di seluruh workbook berubah otomatis."),
        ("Demo Acak Ulang (F9)", "Ubah saklar di Parameter_Skenario!C6 dari 1 (Beku/Reproducible) menjadi 0 (RAND() hidup), lalu tekan F9 (Excel) atau Ctrl+Shift+F9 (LibreOffice). Seluruh 7 skenario serentak mengundi 100 universe baru yang sama."),
        ("Kompatibilitas", "Hanya memakai fungsi standar portabel: IF, MAX, MIN, AVERAGE, MEDIAN, COUNTIF, COUNTIFS, SUM, SUMPRODUCT, INDEX, MATCH, ROUND, SQRT, RAND. Berjalan di Excel, LibreOffice Calc, dan Google Sheets."),
        ("D. Catatan Asumsi & Keterbatasan", None),
        ("Pemetaan Risiko", "Pada file ini setiap risiko PMP-01 (17 risiko) dipetakan 1-ke-1 ke aktivitas domain yang paling relevan di P-FNE-01 (tercatat di sheet Risiko) agar seluruh simulasi 100% rumus ringkas, cepat dibuka, dan mudah diaudit."),
        ("Antrean Sumber Daya", "Setiap konfigurasi resource (Baseline 16 org, DevOps=1, Backend=1) menggunakan urutan antrean FCFS deterministik (dicatat di kolom Menunggu_Orang pada Jadwal_dan_Resource). Jika aktivitas sebelumnya milik petugas yang sama molor, aktivitas berikutnya ikut menunggu."),
    ]
    r_cur = 4
    ws_rm.cell(row=r_cur, column=1, value="Bagian / Topik")
    ws_rm.cell(row=r_cur, column=2, value="Penjelasan")
    ws_rm.merge_cells(f"B{r_cur}:D{r_cur}")
    style_range_row(ws_rm, r_cur, 1, 4, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_LEFT)
    ws_rm.row_dimensions[r_cur].height = 22
    r_cur += 1

    for topic, desc in rm_rows:
        if desc is None:
            ws_rm.cell(row=r_cur, column=1, value=topic)
            ws_rm.merge_cells(f"A{r_cur}:D{r_cur}")
            style_range_row(ws_rm, r_cur, 1, 4, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
            ws_rm.row_dimensions[r_cur].height = 22
        else:
            ws_rm.cell(row=r_cur, column=1, value=topic)
            ws_rm.cell(row=r_cur, column=2, value=desc)
            ws_rm.merge_cells(f"B{r_cur}:D{r_cur}")
            style_range_row(ws_rm, r_cur, 1, 4, font=F_BODY, border=BORDER_CELL, align=AL_LEFT)
            ws_rm.cell(row=r_cur, column=1).font = F_BOLD
            ws_rm.row_dimensions[r_cur].height = max(24, int(len(desc) / 92 + 1) * 16)
        r_cur += 1

    r_cur += 1
    ws_rm.cell(row=r_cur, column=1, value="E. Daftar Isi Sheet (13 Sheet)")
    ws_rm.merge_cells(f"A{r_cur}:D{r_cur}")
    style_range_row(ws_rm, r_cur, 1, 4, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    ws_rm.row_dimensions[r_cur].height = 22
    r_cur += 1

    toc_hdr = ("No", "Nama Sheet", "Peran", "Isi Utama")
    for ci, h in enumerate(toc_hdr, 1):
        ws_rm.cell(row=r_cur, column=ci, value=h)
    style_range_row(ws_rm, r_cur, 1, 4, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_LEFT)
    ws_rm.cell(row=r_cur, column=1).alignment = AL_CENTER
    r_cur += 1

    toc_items = [
        (1, "README", "Panduan", "Alur eksperimen, definisi ambang telat, dan cara pakai file."),
        (2, "Hasil_dan_Perbandingan", "Utama (Bimbingan)", "Laporan Baseline lengkap, tabel perbandingan 7 skenario, 2 grafik, dan 6 cek otomatis."),
        (3, "Parameter_Skenario", "Input Kendali", "Pengaturan umum (sel kuning), kelas CR, skala risiko, dan matriks 7 skenario."),
        (4, "Jadwal_dan_Resource", "Data PMP-01", "40 aktivitas, predecessor, petugas & jadwal deterministik (S0, S1a, S1b), 16 personel."),
        (5, "Risiko", "Data PMP-01", "17 risiko PMP-01 §12.5.1, peluang, dampak efektif, dan pemetaan aktivitas terdampak."),
        (6, "Bilangan_Acak", "Mesin Acak", "100 iterasi × 137 kolom bilangan acak beku / RAND() hidup (Common Random Numbers)."),
        (7, "Sim_S0_Baseline", "Simulasi", "100 iterasi kondisi Baseline (normal: 16 org, CR 10%, f=0,4)."),
        (8, "Sim_S1a_DevOps1", "Simulasi", "100 iterasi perlakuan DevOps dibatasi 1 orang."),
        (9, "Sim_S1b_Backend1", "Simulasi", "100 iterasi perlakuan Backend dibatasi 1 orang."),
        (10, "Sim_S2a_CR_5pct", "Simulasi", "100 iterasi perlakuan peluang CR ditekan ke 5%."),
        (11, "Sim_S2b_CR_25pct", "Simulasi", "100 iterasi perlakuan peluang CR dinaikkan ke 25%."),
        (12, "Sim_S3a_Mitigasi_Kuat", "Simulasi", "100 iterasi perlakuan mitigasi risiko kuat (f=0,2)."),
        (13, "Sim_S3b_Tanpa_Mitigasi", "Simulasi", "100 iterasi perlakuan tanpa mitigasi risiko (f=1,0)."),
    ]
    for no, sn, role, desc in toc_items:
        ws_rm.cell(row=r_cur, column=1, value=no)
        link_cell = ws_rm.cell(row=r_cur, column=2, value=sn)
        link_cell.hyperlink = f"#'{sn}'!A1"
        ws_rm.cell(row=r_cur, column=3, value=role)
        ws_rm.cell(row=r_cur, column=4, value=desc)
        style_range_row(ws_rm, r_cur, 1, 4, font=F_BODY, border=BORDER_CELL, align=AL_LEFT)
        ws_rm.cell(row=r_cur, column=1).alignment = AL_CENTER
        link_cell.font = F_LINK
        ws_rm.row_dimensions[r_cur].height = 20
        r_cur += 1

    ws_rm.column_dimensions["A"].width = 24
    ws_rm.column_dimensions["B"].width = 28
    ws_rm.column_dimensions["C"].width = 20
    ws_rm.column_dimensions["D"].width = 66
    ws_rm.freeze_panes = "A3"

    # Pre-create sheets in exact order so hyperlinks and formulas match
    ws_res = wb.create_sheet("Hasil_dan_Perbandingan")
    ws_par = wb.create_sheet("Parameter_Skenario")
    ws_jad = wb.create_sheet("Jadwal_dan_Resource")
    ws_ris = wb.create_sheet("Risiko")
    ws_rnd = wb.create_sheet("Bilangan_Acak")
    sim_sheets = {sc["code"]: wb.create_sheet(sc["sheet"]) for sc in SCENARIOS}

    # =========================================================================
    # SHEET 3: Parameter_Skenario
    # =========================================================================
    ws_par["A1"] = "Parameter Umum & Matriks Skenario Eksperimen (P-FNE-01)"
    ws_par["A1"].font = F_TITLE
    ws_par.merge_cells("A1:G1")
    ws_par.row_dimensions[1].height = 26

    ws_par["A2"] = "Sel kuning muda adalah nilai input yang dapat diubah. Sel putih adalah rumus otomatis."
    ws_par["A2"].font = F_SUB
    ws_par.merge_cells("A2:G2")

    # Block 1: Pengaturan Umum (rows 3-6)
    ws_par["A3"] = "1. Pengaturan Umum"
    ws_par.merge_cells("A3:G3")
    style_range_row(ws_par, 3, 1, 7, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    gen_rows = [
        (4, "BATAS_5", "Batas terlambat utama (fraksi dari T)", 0.05, "0.0%", "PMP-01 Change Control: perubahan jadwal > 5% baseline wajib disetujui Sponsor."),
        (5, "BATAS_10", "Batas eskalasi (fraksi dari T)", 0.10, "0.0%", "PMP-01: schedule delay > 10% baseline dieskalasi ke Sponsor."),
        (6, "MODE_ACAK", "Saklar bilangan acak (1=Beku, 0=RAND hidup)", 1, "0", "1 = hasil tetap & reproducible; 0 = acak ulang semua skenario saat tekan F9."),
    ]
    for r, kode, lbl, val, nf, note in gen_rows:
        ws_par.cell(row=r, column=1, value=kode)
        ws_par.cell(row=r, column=2, value=lbl)
        c_val = ws_par.cell(row=r, column=3, value=val)
        c_val.number_format = nf
        ws_par.cell(row=r, column=4, value=note)
        ws_par.merge_cells(f"D{r}:G{r}")
        style_range_row(ws_par, r, 1, 7, font=F_BODY, border=BORDER_CELL, align=AL_LEFT)
        c_val.fill = FILL_INPUT
        c_val.font = F_BOLD
        c_val.alignment = AL_CENTER
        ws_par.cell(row=r, column=1).alignment = AL_CENTER
        ws_par.row_dimensions[r].height = 21

    # Block 2: Kelas Kesulitan CR (rows 8-12)
    ws_par["A8"] = "2. Kelas Kesulitan Change Request (CR) — Tambahan Durasi Aktivitas"
    ws_par.merge_cells("A8:G8")
    style_range_row(ws_par, 8, 1, 7, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    cr_hdr = ["Kelas", "Peluang Kelas", "Tambahan Min", "Tambahan Maks", "Batas Kumulatif", "Sumber / Keterangan", ""]
    for ci, h in enumerate(cr_hdr[:6], 1):
        ws_par.cell(row=9, column=ci, value=h)
    ws_par.merge_cells("F9:G9")
    style_range_row(ws_par, 9, 1, 7, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)

    cum = 0.0
    for idx, (kls, prob, lo, hi) in enumerate(CR_CLASSES):
        r = 10 + idx
        cum += prob
        ws_par.cell(row=r, column=1, value=kls)
        ws_par.cell(row=r, column=2, value=prob).number_format = "0.0%"
        ws_par.cell(row=r, column=3, value=lo).number_format = "0.0%"
        ws_par.cell(row=r, column=4, value=hi).number_format = "0.0%"
        ws_par.cell(row=r, column=5, value=f"=SUM($B$10:B{r})").number_format = "0.0%"
        record_cache("Parameter_Skenario", f"E{r}", cum)
        note = "Contoh dosen (bimbingan 7 Okt 2026); peluang kelas = asumsi kelompok." if idx == 0 else "Idem."
        ws_par.cell(row=r, column=6, value=note)
        ws_par.merge_cells(f"F{r}:G{r}")
        style_range_row(ws_par, r, 1, 7, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        for ci in (2, 3, 4):
            ws_par.cell(row=r, column=ci).fill = FILL_INPUT
        ws_par.cell(row=r, column=6).alignment = AL_LEFT

    # Block 3: Skala Dampak Risiko Level 1-5 (rows 14-20)
    ws_par["A14"] = "3. Skala Dampak Jadwal Risiko (PMP-01 §9.3.1 Probability-Impact Matrix)"
    ws_par.merge_cells("A14:G14")
    style_range_row(ws_par, 14, 1, 7, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    rk_hdr = ["Kode", "Level", "Skala Dampak", "Deskripsi di PMP-01", "Dampak Efektif (S0)", "Catatan", ""]
    for ci, h in enumerate(rk_hdr[:6], 1):
        ws_par.cell(row=15, column=ci, value=h)
    ws_par.merge_cells("F15:G15")
    style_range_row(ws_par, 15, 1, 7, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)

    for lvl in range(1, 6):
        r = 15 + lvl
        sc_val, sc_desc = IMPACT_SCALE[lvl]
        ws_par.cell(row=r, column=1, value=f"LVL-{lvl}")
        ws_par.cell(row=r, column=2, value=lvl)
        ws_par.cell(row=r, column=3, value=sc_val).number_format = "0.0%"
        ws_par.cell(row=r, column=4, value=sc_desc)
        ws_par.cell(row=r, column=5, value=f"=C{r}*$E$24").number_format = "0.0%"
        record_cache("Parameter_Skenario", f"E{r}", sc_val * 0.40)
        ws_par.cell(row=r, column=6, value="Nilai tengah rentang; >20% diambil 25%.")
        ws_par.merge_cells(f"F{r}:G{r}")
        style_range_row(ws_par, r, 1, 7, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_par.cell(row=r, column=3).fill = FILL_INPUT
        ws_par.cell(row=r, column=4).alignment = AL_LEFT
        ws_par.cell(row=r, column=6).alignment = AL_LEFT

    # Block 4: Matriks Parameter 7 Skenario (rows 22-30)
    ws_par["A22"] = "4. Matriks Parameter 7 Skenario Eksperimen (Variabel Bebas X)"
    ws_par.merge_cells("A22:G22")
    style_range_row(ws_par, 22, 1, 7, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    sc_hdr = ["Kode", "Nama Skenario", "Variabel Bebas Disetel (X)", "Peluang CR", "Faktor Mitigasi f", "Kapasitas Resource", "Determ. (hari)"]
    for ci, h in enumerate(sc_hdr, 1):
        ws_par.cell(row=23, column=ci, value=h)
    style_range_row(ws_par, 23, 1, 7, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)

    det_ref_map = {
        "base": "=Jadwal_dan_Resource!$G$45",
        "s1a": "=Jadwal_dan_Resource!$I$45",
        "s1b": "=Jadwal_dan_Resource!$K$45",
    }
    for i, sc in enumerate(SCENARIOS):
        r = 24 + i
        ws_par.cell(row=r, column=1, value=sc["code"])
        ws_par.cell(row=r, column=2, value=sc["name"])
        ws_par.cell(row=r, column=3, value=sc["x_desc"])
        ws_par.cell(row=r, column=4, value=sc["p_cr"]).number_format = "0.0%"
        ws_par.cell(row=r, column=5, value=sc["f_mit"]).number_format = "0.00"
        ws_par.cell(row=r, column=6, value=sc["cap_label"])
        ws_par.cell(row=r, column=7, value=det_ref_map[sc["cap_key"]]).number_format = "0"
        record_cache("Parameter_Skenario", f"G{r}", t_dets[sc["cap_key"]])
        style_range_row(ws_par, r, 1, 7, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_par.cell(row=r, column=1).font = F_BOLD
        ws_par.cell(row=r, column=2).alignment = AL_LEFT
        ws_par.cell(row=r, column=3).alignment = AL_LEFT
        ws_par.cell(row=r, column=4).fill = FILL_INPUT
        ws_par.cell(row=r, column=5).fill = FILL_INPUT
        ws_par.row_dimensions[r].height = 22

    for col, w in [("A", 12), ("B", 34), ("C", 40), ("D", 14), ("E", 16), ("F", 24), ("G", 15)]:
        ws_par.column_dimensions[col].width = w
    ws_par.freeze_panes = "A4"

    # =========================================================================
    # SHEET 4: Jadwal_dan_Resource
    # =========================================================================
    ws_jad["A1"] = "Jadwal Aktivitas, Dependensi, & Sumber Daya — P-FNE-01 (PMP-01 §4.2.1 & §4.6.1)"
    ws_jad["A1"].font = F_TITLE
    ws_jad.merge_cells("A1:K1")
    ws_jad.row_dimensions[1].height = 26

    ws_jad["A2"] = (
        "Jadwal deterministik (tanpa CR & risiko) dihitung dengan rumus Excel untuk 3 konfigurasi "
        "sumber daya: Baseline (16 org, T=131), S1a DevOps=1 (T=136), dan S1b Backend=1 (T=171)."
    )
    ws_jad["A2"].font = F_SUB
    ws_jad.merge_cells("A2:K2")

    jad_hdr = [
        "ID",
        "Aktivitas",
        "Durasi (hari)",
        "Predecessor",
        "Role",
        "Petugas (S0)",
        "Selesai S0",
        "Petugas (S1a)",
        "Selesai S1a",
        "Petugas (S1b)",
        "Selesai S1b",
    ]
    for ci, h in enumerate(jad_hdr, 1):
        ws_jad.cell(row=3, column=ci, value=h)
    style_range_row(ws_jad, 3, 1, 11, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_jad.row_dimensions[3].height = 26

    def build_det_formula(a, info, col_letter):
        deps = list(a["preds"]) + ([info["wait_act"]] if info["wait_act"] else [])
        refs = [f"{col_letter}{4 + act_idx[d]}" for d in deps]
        jd = info["join_day"]
        if not refs and jd <= 1:
            return f"=C{4 + act_idx[a['id']]}"
        args = list(refs)
        if jd > 1:
            args.append(str(jd - 1))
        return f"=MAX({','.join(args)})+C{4 + act_idx[a['id']]}"

    for i, a in enumerate(activities):
        r = 4 + i
        ws_jad.cell(row=r, column=1, value=a["id"])
        ws_jad.cell(row=r, column=2, value=a["name"])
        ws_jad.cell(row=r, column=3, value=a["dur"]).number_format = "0"
        ws_jad.cell(row=r, column=4, value=a["pred_str"])
        ws_jad.cell(row=r, column=5, value=a["role"])

        for c_off, key, col_l in [(6, "base", "G"), (8, "s1a", "I"), (10, "s1b", "K")]:
            info = plans[key][a["id"]]
            p_lbl = info["person"] + (f" (tunggu {info['wait_act']})" if info["wait_act"] else "")
            ws_jad.cell(row=r, column=c_off, value=p_lbl)
            f_str = build_det_formula(a, info, col_l)
            ws_jad.cell(row=r, column=c_off + 1, value=f_str).number_format = "0"
            record_cache("Jadwal_dan_Resource", f"{col_l}{r}", info["end"])

        style_range_row(ws_jad, r, 1, 11, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_jad.cell(row=r, column=2).alignment = AL_LEFT_NOWRAP
        ws_jad.cell(row=r, column=4).alignment = AL_LEFT_NOWRAP
        ws_jad.cell(row=r, column=6).alignment = AL_LEFT_NOWRAP
        ws_jad.cell(row=r, column=8).alignment = AL_LEFT_NOWRAP
        ws_jad.cell(row=r, column=10).alignment = AL_LEFT_NOWRAP

    # Summary row 45
    ws_jad.cell(row=45, column=2, value="TOTAL DURASI / SELESAI PROYEK DETERMINISTIK (T)")
    ws_jad.cell(row=45, column=3, value="=SUM(C4:C43)").number_format = "0"
    record_cache("Jadwal_dan_Resource", "C45", sum(a["dur"] for a in activities))
    ws_jad.cell(row=45, column=6, value="Baseline T =")
    ws_jad.cell(row=45, column=7, value="=MAX(G4:G43)").number_format = "0"
    record_cache("Jadwal_dan_Resource", "G45", t_dets["base"])
    ws_jad.cell(row=45, column=8, value="S1a T =")
    ws_jad.cell(row=45, column=9, value="=MAX(I4:I43)").number_format = "0"
    record_cache("Jadwal_dan_Resource", "I45", t_dets["s1a"])
    ws_jad.cell(row=45, column=10, value="S1b T =")
    ws_jad.cell(row=45, column=11, value="=MAX(K4:K43)").number_format = "0"
    record_cache("Jadwal_dan_Resource", "K45", t_dets["s1b"])
    style_range_row(ws_jad, 45, 1, 11, font=F_BOLD, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    ws_jad.cell(row=45, column=2).alignment = AL_LEFT

    # Table B: 16 Personel (starts row 48)
    ws_jad["A48"] = "Tabel B — Daftar 16 Personel Tim P-FNE-01 (PMP-01 §4.6.1)"
    ws_jad.merge_cells("A48:K48")
    style_range_row(ws_jad, 48, 1, 11, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    res_hdr = ["Orang", "Role", "Mulai (hari)", "Selesai (hari)", "Aktif S0", "Aktif S1a", "Aktif S1b", "Sumber PMP-01", "", "", ""]
    for ci, h in enumerate(res_hdr[:8], 1):
        ws_jad.cell(row=49, column=ci, value=h)
    ws_jad.merge_cells("H49:K49")
    style_range_row(ws_jad, 49, 1, 11, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)

    for idx, res in enumerate(resources):
        r = 50 + idx
        p = res["person"]
        ws_jad.cell(row=r, column=1, value=p)
        ws_jad.cell(row=r, column=2, value=res["role"])
        ws_jad.cell(row=r, column=3, value=res["start_day"]).number_format = "0"
        ws_jad.cell(row=r, column=4, value=res["end_day"] if res["end_day"] else "s.d. selesai")
        ws_jad.cell(row=r, column=5, value="Ya" if p in active_sets["base"] else "Tidak")
        ws_jad.cell(row=r, column=6, value="Ya" if p in active_sets["s1a"] else "Tidak")
        ws_jad.cell(row=r, column=7, value="Ya" if p in active_sets["s1b"] else "Tidak")
        ws_jad.cell(row=r, column=8, value=res["source"])
        ws_jad.merge_cells(f"H{r}:K{r}")
        style_range_row(ws_jad, r, 1, 11, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_jad.cell(row=r, column=8).alignment = AL_LEFT_NOWRAP
        if p not in active_sets["s1a"]:
            ws_jad.cell(row=r, column=6).fill = FILL_BAD
        if p not in active_sets["s1b"]:
            ws_jad.cell(row=r, column=7).fill = FILL_BAD

    for col, w in [
        ("A", 8), ("B", 34), ("C", 13), ("D", 22), ("E", 11),
        ("F", 22), ("G", 11), ("H", 22), ("I", 11), ("J", 22), ("K", 11),
    ]:
        ws_jad.column_dimensions[col].width = w
    ws_jad.freeze_panes = "C4"

    # =========================================================================
    # SHEET 5: Risiko
    # =========================================================================
    ws_ris["A1"] = "Register 17 Risiko P-FNE-01 & Pemetaan ke Aktivitas Terdampak (PMP-01 §12.5.1)"
    ws_ris["A1"].font = F_TITLE
    ws_ris.merge_cells("A1:H1")
    ws_ris.row_dimensions[1].height = 26

    ws_ris["A2"] = "Dampak Efektif (S0) = Skala Dampak × Faktor Mitigasi f. Setiap risiko dipetakan 1-ke-1 ke aktivitas paling relevan."
    ws_ris["A2"].font = F_SUB
    ws_ris.merge_cells("A2:H2")

    ris_hdr = ["ID", "Nama Risiko", "Peluang Register", "Level Dampak", "Skala Dampak", "Dampak Efektif (S0)", "Aktivitas Terdampak", "Sumber PMP-01"]
    for ci, h in enumerate(ris_hdr, 1):
        ws_ris.cell(row=3, column=ci, value=h)
    style_range_row(ws_ris, 3, 1, 8, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_ris.row_dimensions[3].height = 24

    for idx, rk in enumerate(risks):
        r = 4 + idx
        sc_val = IMPACT_SCALE[rk["level"]][0]
        ws_ris.cell(row=r, column=1, value=rk["id"])
        ws_ris.cell(row=r, column=2, value=rk["name"])
        c_p = ws_ris.cell(row=r, column=3, value=rk["prob"])
        c_p.number_format = "0.0%"
        ws_ris.cell(row=r, column=4, value=rk["level"]).number_format = "0"
        ws_ris.cell(row=r, column=5, value=f"=INDEX(Parameter_Skenario!$C$16:$C$20,MATCH(D{r},Parameter_Skenario!$B$16:$B$20,0))").number_format = "0.0%"
        record_cache("Risiko", f"E{r}", sc_val)
        ws_ris.cell(row=r, column=6, value=f"=E{r}*Parameter_Skenario!$E$24").number_format = "0.0%"
        record_cache("Risiko", f"F{r}", sc_val * 0.40)
        ws_ris.cell(row=r, column=7, value=rk["target"])
        ws_ris.cell(row=r, column=8, value=rk["source"])
        style_range_row(ws_ris, r, 1, 8, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_ris.cell(row=r, column=2).alignment = AL_LEFT_NOWRAP
        ws_ris.cell(row=r, column=8).alignment = AL_LEFT_NOWRAP
        c_p.fill = FILL_INPUT

    ws_ris.cell(row=22, column=2, value="Jumlah risiko disimulasikan")
    ws_ris.cell(row=22, column=3, value="=COUNTA(A4:A20)").number_format = "0"
    record_cache("Risiko", "C22", 17)
    style_range_row(ws_ris, 22, 1, 8, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)
    ws_ris.cell(row=22, column=2).alignment = AL_LEFT

    for col, w in [("A", 10), ("B", 38), ("C", 16), ("D", 13), ("E", 14), ("F", 18), ("G", 19), ("H", 30)]:
        ws_ris.column_dimensions[col].width = w
    ws_ris.freeze_panes = "A4"

    # =========================================================================
    # SHEET 6: Bilangan_Acak (Common Random Numbers: 100 iterasi x 137 kolom)
    # =========================================================================
    ws_rnd["A1"] = "Bilangan Acak Bersama (Common Random Numbers) — 100 Universe × 137 Undian"
    ws_rnd["A1"].font = F_TITLE
    ws_rnd.merge_cells("A1:N1")

    ws_rnd["A2"] = "Saklar di Parameter_Skenario!C6: 1=Beku, 0=RAND() hidup (F9)"
    ws_rnd.merge_cells("A2:N2")
    ws_rnd["A2"].font = F_SUB

    # Baris 2 kolom DQ..EG menyimpan rujukan peluang risiko untuk rumus SUMPRODUCT
    for k, rk in enumerate(risks):
        col_i = 121 + k  # DQ = 121
        c_ref = ws_rnd.cell(row=2, column=col_i, value=f"=Risiko!C{4 + k}")
        c_ref.number_format = "0.0%"
        c_ref.fill = FILL_HDR
        c_ref.font = F_SMALL
        c_ref.alignment = AL_CENTER
        record_cache("Bilangan_Acak", f"{get_column_letter(col_i)}2", rk["prob"])

    # Baris 3: Header kolom
    for j, a in enumerate(activities):
        for blk_idx, prefix in enumerate(["uCR_", "uKls_", "uBsr_"]):
            col_i = 1 + blk_idx * 40 + j
            cell = ws_rnd.cell(row=3, column=col_i, value=f"{prefix}{a['id']}")
            cell.font = F_HDR
            cell.fill = FILL_RAND
            cell.border = BORDER_HDR
            cell.alignment = AL_CENTER
    for k, rk in enumerate(risks):
        col_i = 121 + k
        cell = ws_rnd.cell(row=3, column=col_i, value=f"uRisk_{rk['id']}")
        cell.font = F_HDR
        cell.fill = FILL_HDR_WARN
        cell.border = BORDER_HDR
        cell.alignment = AL_CENTER

    # Baris 4..103: nilai rumus =IF(Parameter_Skenario!$C$6=1, frozen, RAND())
    for it in range(N_ITER):
        r = 4 + it
        for j in range(40):
            for blk_idx, key in enumerate(["u_cr", "u_cls", "u_mag"]):
                col_i = 1 + blk_idx * 40 + j
                val = rng_data[key][it][j]
                c = ws_rnd.cell(row=r, column=col_i, value=f"=IF(Parameter_Skenario!$C$6=1,{val:.8f},RAND())")
                c.number_format = "0.000"
                record_cache("Bilangan_Acak", f"{get_column_letter(col_i)}{r}", val)
        for k in range(17):
            col_i = 121 + k
            val = rng_data["u_risk"][it][k]
            c = ws_rnd.cell(row=r, column=col_i, value=f"=IF(Parameter_Skenario!$C$6=1,{val:.8f},RAND())")
            c.number_format = "0.000"
            record_cache("Bilangan_Acak", f"{get_column_letter(col_i)}{r}", val)

    for col_i in range(1, 138):
        ws_rnd.column_dimensions[get_column_letter(col_i)].width = 11
    ws_rnd.freeze_panes = "A4"

    # =========================================================================
    # SHEETS 7..13: 7 Sheet Simulasi
    # =========================================================================
    for sc_idx, sc in enumerate(SCENARIOS):
        code = sc["code"]
        sname = sc["sheet"]
        ws = sim_sheets[code]
        par_row = 24 + sc_idx
        p_cr_ref = f"Parameter_Skenario!$D${par_row}"
        f_mit_ref = f"Parameter_Skenario!$E${par_row}"
        plan = plans[sc["cap_key"]]
        res_data = sim_results[code]["rows"]

        ws["A1"] = f"{code}: {sc['name']} — 100 Iterasi (100 Universe)"
        ws["A1"].font = F_TITLE
        ws.merge_cells("A1:I1")
        ws.row_dimensions[1].height = 24

        ws["A2"] = f"Perlakuan X: {sc['x_desc']} | Patokan Baseline T = 131 hari | Ambang terlambat > 5% T = 137,55 hari"
        ws["A2"].font = F_SUB
        ws.merge_cells("A2:I2")

        hdrs = [
            "Iterasi",
            "Selesai (hari)",
            "Telat vs T (hari)",
            "Status (>5% T)",
            "Telat >5% T",
            "Telat >10% T",
            "Telat >0 h",
            "Jml CR",
            "Jml Risiko",
        ]
        for ci, h in enumerate(hdrs, 1):
            ws.cell(row=3, column=ci, value=h)
        style_range_row(ws, 3, 1, 9, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)

        for j, a in enumerate(activities):
            c_dur = ws.cell(row=3, column=10 + j, value=f"Dur_{a['id']}")
            c_dur.font = F_HDR
            c_dur.fill = FILL_HDR
            c_dur.border = BORDER_HDR
            c_dur.alignment = AL_CENTER
            c_fin = ws.cell(row=3, column=50 + j, value=f"Fin_{a['id']}")
            c_fin.font = F_HDR
            c_fin.fill = FILL_SOFT
            c_fin.border = BORDER_HDR
            c_fin.alignment = AL_CENTER
        ws.row_dimensions[3].height = 24

        for it in range(N_ITER):
            r = 4 + it
            rd = res_data[it]

            # Ringkasan kiri (A..I)
            ws.cell(row=r, column=1, value=it + 1).number_format = "0"
            ws.cell(row=r, column=2, value=f"=MAX(AX{r}:CM{r})").number_format = "0.00"
            ws.cell(row=r, column=3, value=f"=B{r}-Jadwal_dan_Resource!$G$45").number_format = "0.00"
            c_st = ws.cell(
                row=r,
                column=4,
                value=f'=IF(C{r}>Parameter_Skenario!$C$4*Jadwal_dan_Resource!$G$45,"Terlambat","Tepat Waktu")',
            )
            ws.cell(
                row=r,
                column=5,
                value=f"=IF(C{r}>Parameter_Skenario!$C$4*Jadwal_dan_Resource!$G$45,1,0)",
            ).number_format = "0"
            ws.cell(
                row=r,
                column=6,
                value=f"=IF(C{r}>Parameter_Skenario!$C$5*Jadwal_dan_Resource!$G$45,1,0)",
            ).number_format = "0"
            ws.cell(row=r, column=7, value=f"=IF(C{r}>0,1,0)").number_format = "0"
            ws.cell(
                row=r,
                column=8,
                value=f'=COUNTIF(Bilangan_Acak!A{r}:AN{r},"<"&{p_cr_ref})',
            ).number_format = "0"
            ws.cell(
                row=r,
                column=9,
                value=f"=SUMPRODUCT((Bilangan_Acak!DQ{r}:EG{r}<Bilangan_Acak!$DQ$2:$EG$2)*1)",
            ).number_format = "0"

            record_cache(sname, f"B{r}", rd["selesai"])
            record_cache(sname, f"C{r}", rd["delay"])
            record_cache(sname, f"D{r}", rd["status"])
            record_cache(sname, f"E{r}", rd["gt5"])
            record_cache(sname, f"F{r}", rd["gt10"])
            record_cache(sname, f"G{r}", rd["gt0"])
            record_cache(sname, f"H{r}", rd["n_cr"])
            record_cache(sname, f"I{r}", rd["n_risk"])

            style_range_row(ws, r, 1, 9, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
            if rd["gt5"] == 1:
                c_st.fill = FILL_BAD
                c_st.font = F_BAD
            else:
                c_st.fill = FILL_OK
                c_st.font = F_OK

            # Durasi final A01..A40 (kolom J..AW = 10..49)
            for j, a in enumerate(activities):
                u_cr_c = get_column_letter(1 + j)
                u_cls_c = get_column_letter(41 + j)
                u_mag_c = get_column_letter(81 + j)
                dur_ref = f"Jadwal_dan_Resource!$C${4 + j}"
                cr_expr = (
                    f"IF(Bilangan_Acak!{u_cr_c}{r}<{p_cr_ref},"
                    f"IF(Bilangan_Acak!{u_cls_c}{r}<Parameter_Skenario!$E$10,"
                    f"Parameter_Skenario!$C$10+Bilangan_Acak!{u_mag_c}{r}*(Parameter_Skenario!$D$10-Parameter_Skenario!$C$10),"
                    f"IF(Bilangan_Acak!{u_cls_c}{r}<Parameter_Skenario!$E$11,"
                    f"Parameter_Skenario!$C$11,Parameter_Skenario!$C$12)),0)"
                )
                if a["id"] in risk_by_target:
                    rk_i, _ = risk_by_target[a["id"]]
                    u_rk_c = get_column_letter(121 + rk_i)
                    rk_row = 4 + rk_i
                    risk_expr = (
                        f"+IF(Bilangan_Acak!{u_rk_c}{r}<Risiko!$C${rk_row},"
                        f"{dur_ref}*Risiko!$E${rk_row}*{f_mit_ref},0)"
                    )
                else:
                    risk_expr = ""
                col_d = 10 + j
                c_d = ws.cell(row=r, column=col_d, value=f"=ROUND({dur_ref}*(1+{cr_expr}){risk_expr},4)")
                c_d.number_format = "0.00"
                record_cache(sname, f"{get_column_letter(col_d)}{r}", rd["durs"][j])

            # Selesai aktual A01..A40 (kolom AX..CM = 50..89)
            for j, a in enumerate(activities):
                info = plan[a["id"]]
                deps = list(a["preds"]) + ([info["wait_act"]] if info["wait_act"] else [])
                refs = [f"{get_column_letter(50 + act_idx[d])}{r}" for d in deps]
                dur_cell = f"{get_column_letter(10 + j)}{r}"
                if not refs and info["join_day"] <= 1:
                    f_fin = f"={dur_cell}"
                else:
                    args = list(refs)
                    if info["join_day"] > 1:
                        args.append(str(info["join_day"] - 1))
                    f_fin = f"=MAX({','.join(args)})+{dur_cell}"
                col_f = 50 + j
                c_f = ws.cell(row=r, column=col_f, value=f_fin)
                c_f.number_format = "0.00"
                record_cache(sname, f"{get_column_letter(col_f)}{r}", rd["fins"][j])

        # Set widths
        widths_left = [8, 13, 15, 14, 11, 12, 10, 9, 10]
        for ci, w in enumerate(widths_left, 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
        for ci in range(10, 90):
            ws.column_dimensions[get_column_letter(ci)].width = 9.5
        ws.freeze_panes = "J4"

    # =========================================================================
    # SHEET 2: Hasil_dan_Perbandingan (Halaman Utama Presentasi Bimbingan)
    # =========================================================================
    ws_res["A1"] = "Hasil Simulasi Baseline & Perbandingan Skenario Eksperimen (P-FNE-01)"
    ws_res["A1"].font = F_TITLE
    ws_res.merge_cells("A1:M1")
    ws_res.row_dimensions[1].height = 28

    ws_res["A2"] = (
        "100 iterasi (100 universe) per skenario | Patokan jadwal rencana T = 131 hari | "
        "Semua angka adalah rumus hidup yang merujuk ke sheet Sim_* dan Parameter_Skenario."
    )
    ws_res["A2"].font = F_SUB
    ws_res.merge_cells("A2:M2")
    ws_res.row_dimensions[2].height = 20

    # --- BAGIAN A: Laporan Lengkap Baseline S0 ---
    ws_res["A4"] = "A. Laporan Lengkap Simulasi Baseline (S0 — Kondisi Normal, 100 Iterasi)"
    ws_res.merge_cells("A4:E4")
    style_range_row(ws_res, 4, 1, 5, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    s0 = sim_results["S0"]
    base_metrics = [
        ("Patokan Jadwal Rencana (T)", "=Jadwal_dan_Resource!$G$45", "0.00", "hari", t_plan),
        ("Batas Toleransi Tepat Waktu (T + 5% T)", "=Jadwal_dan_Resource!$G$45*(1+Parameter_Skenario!$C$4)", "0.00", "hari", t_plan * 1.05),
        ("Batas Eskalasi (T + 10% T)", "=Jadwal_dan_Resource!$G$45*(1+Parameter_Skenario!$C$5)", "0.00", "hari", t_plan * 1.10),
        ("Jumlah Iterasi", "=COUNT(Sim_S0_Baseline!B4:B103)", "0", "universe", N_ITER),
        ("Iterasi Tepat Waktu (≤ 5% T)", "=B9-B11", "0", "iterasi", s0["cnt_ontime"]),
        ("Iterasi Terlambat (> 5% T)", "=SUM(Sim_S0_Baseline!E4:E103)", "0", "iterasi", s0["cnt_late5"]),
        ("% Tepat Waktu (≤ 5% T)", "=B10/B9", "0.0%", "%", s0["p_ontime"]),
        ("% Terlambat > 5% T — P(telat utama)", "=B11/B9", "0.0%", "%", s0["p_late5"]),
        ("Galat Baku P(telat > 5% T)", "=SQRT(B13*(1-B13)/B9)", "0.0%", "SE", s0["se_p5"]),
        ("% Terlambat Eskalasi (> 10% T)", "=AVERAGE(Sim_S0_Baseline!F4:F103)", "0.0%", "%", s0["p_late10"]),
        ("Rata-rata Hari Selesai", "=AVERAGE(Sim_S0_Baseline!B4:B103)", "0.00", "hari", s0["avg_selesai"]),
        ("Median Hari Selesai (P50)", "=MEDIAN(Sim_S0_Baseline!B4:B103)", "0.00", "hari", s0["med_selesai"]),
        ("Rata-rata Keterlambatan vs Rencana", "=AVERAGE(Sim_S0_Baseline!C4:C103)", "0.00", "hari", s0["avg_delay"]),
        ("Median Keterlambatan vs Rencana", "=MEDIAN(Sim_S0_Baseline!C4:C103)", "0.00", "hari", s0["med_delay"]),
        ("Batas Bawah (Hari Selesai Minimum)", "=MIN(Sim_S0_Baseline!B4:B103)", "0.00", "hari", s0["min_selesai"]),
        ("Batas Atas (Hari Selesai Maksimum)", "=MAX(Sim_S0_Baseline!B4:B103)", "0.00", "hari", s0["max_selesai"]),
        ("Rentang Paling Sering Muncul (Modus)", '=INDEX(G6:G11,MATCH(MAX(J6:J11),J6:J11,0))&" hari ("&TEXT(MAX(J6:J11)/B9,"0%")&")"', "@", "kelas 3 hari", f"{max(hist_data, key=lambda x: x[3])[0]} hari ({max(hist_data, key=lambda x: x[3])[3]}%)"),
    ]
    ws_res.cell(row=5, column=1, value="Metrik Baseline (S0)")
    ws_res.cell(row=5, column=2, value="Nilai")
    ws_res.cell(row=5, column=3, value="Satuan")
    ws_res.merge_cells("C5:E5")
    style_range_row(ws_res, 5, 1, 5, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_res.cell(row=5, column=1).alignment = AL_LEFT

    for idx, (lbl, f_str, nf, unit, cval) in enumerate(base_metrics):
        r = 6 + idx  # rows 6..22
        ws_res.cell(row=r, column=1, value=lbl)
        cv = ws_res.cell(row=r, column=2, value=f_str)
        cv.number_format = nf
        record_cache("Hasil_dan_Perbandingan", f"B{r}", cval)
        ws_res.cell(row=r, column=3, value=unit)
        ws_res.merge_cells(f"C{r}:E{r}")
        style_range_row(ws_res, r, 1, 5, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_res.cell(row=r, column=1).alignment = AL_LEFT
        if r == 12:
            cv.font = F_OK
            cv.fill = FILL_OK
        elif r == 13:
            cv.font = F_BOLD
            cv.fill = FILL_HDR_WARN
        elif r == 22:
            cv.font = F_BOLD
            cv.fill = FILL_SOFT
        ws_res.row_dimensions[r].height = 19

    # --- Tabel Distribusi Frekuensi Baseline S0 (cols G..K, rows 4..12) ---
    ws_res["G4"] = "Distribusi Frekuensi Hari Selesai Baseline (S0)"
    ws_res.merge_cells("G4:K4")
    style_range_row(ws_res, 4, 7, 11, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    h_hdr = ["Rentang (hari)", "Batas Bawah", "Batas Atas", "Frekuensi", "Persentase"]
    for ci, h in enumerate(h_hdr, 7):
        ws_res.cell(row=5, column=ci, value=h)
    style_range_row(ws_res, 5, 7, 11, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)

    for idx, (lbl, lo, hi, cnt, pct) in enumerate(hist_data):
        r = 6 + idx
        ws_res.cell(row=r, column=7, value=lbl)
        ws_res.cell(row=r, column=8, value=lo).number_format = "0"
        ws_res.cell(row=r, column=9, value=hi if hi < 1e8 else 999).number_format = "0"
        if idx < len(hist_data) - 1:
            f_cnt = f'=COUNTIFS(Sim_S0_Baseline!$B$4:$B$103,">="&H{r},Sim_S0_Baseline!$B$4:$B$103,"<"&I{r})'
        else:
            f_cnt = f'=COUNTIFS(Sim_S0_Baseline!$B$4:$B$103,">="&H{r})'
        ws_res.cell(row=r, column=10, value=f_cnt).number_format = "0"
        ws_res.cell(row=r, column=11, value=f"=J{r}/$B$9").number_format = "0.0%"
        record_cache("Hasil_dan_Perbandingan", f"J{r}", cnt)
        record_cache("Hasil_dan_Perbandingan", f"K{r}", pct)
        style_range_row(ws_res, r, 7, 11, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)

    ws_res.cell(row=12, column=7, value="Total")
    ws_res.cell(row=12, column=10, value="=SUM(J6:J11)").number_format = "0"
    ws_res.cell(row=12, column=11, value="=SUM(K6:K11)").number_format = "0.0%"
    record_cache("Hasil_dan_Perbandingan", "J12", sum(x[3] for x in hist_data))
    record_cache("Hasil_dan_Perbandingan", "K12", sum(x[4] for x in hist_data))
    style_range_row(ws_res, 12, 7, 11, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)

    # Chart 1: Histogram Distribusi Baseline S0 (placed at G13:M23)
    ch1 = BarChart()
    ch1.type = "col"
    ch1.title = "Distribusi Hari Selesai Baseline (S0, 100 Iterasi)"
    ch1.y_axis.title = "Frekuensi (iterasi)"
    ch1.x_axis.title = "Rentang Hari Selesai"
    ch1.legend = None
    data_ref1 = Reference(ws_res, min_col=10, min_row=5, max_row=11)
    cats_ref1 = Reference(ws_res, min_col=7, min_row=6, max_row=11)
    ch1.add_data(data_ref1, titles_from_data=True)
    ch1.set_categories(cats_ref1)
    ch1.series[0].graphicalProperties.solidFill = "4472C4"
    ch1.width = 16.5
    ch1.height = 6.2
    ws_res.add_chart(ch1, "G13")

    # --- BAGIAN B: Tabel Perbandingan 7 Skenario (rows 25..33) ---
    ws_res["A25"] = "B. Perbandingan Antar-Skenario (Pengaruh Variabel Bebas X → Probabilitas Keterlambatan Y)"
    ws_res.merge_cells("A25:M25")
    style_range_row(ws_res, 25, 1, 13, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    ws_res.row_dimensions[25].height = 22

    cmp_hdr = [
        "Kode",
        "Nama Skenario",
        "Variabel Bebas Disetel (X)",
        "Determ. (hari)",
        "Tepat Waktu (≤5% T)",
        "Terlambat >5% T (Y)",
        "ΔP vs S0",
        "Terlambat >10% T",
        "Rata-rata Selesai",
        "Rata-rata Telat",
        "Min (hari)",
        "Maks (hari)",
        "Modus (kelas 3 hari)",
    ]
    for ci, h in enumerate(cmp_hdr, 1):
        ws_res.cell(row=26, column=ci, value=h)
    style_range_row(ws_res, 26, 1, 13, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    ws_res.row_dimensions[26].height = 30

    for i, sc in enumerate(SCENARIOS):
        r = 27 + i
        par_r = 24 + i
        sn = sc["sheet"]
        sr = sim_results[sc["code"]]
        ws_res.cell(row=r, column=1, value=f"=Parameter_Skenario!A{par_r}")
        ws_res.cell(row=r, column=2, value=f"=Parameter_Skenario!B{par_r}")
        ws_res.cell(row=r, column=3, value=f"=Parameter_Skenario!C{par_r}")
        ws_res.cell(row=r, column=4, value=f"=Parameter_Skenario!G{par_r}").number_format = "0"
        ws_res.cell(row=r, column=5, value=f"=1-F{r}").number_format = "0.0%"
        ws_res.cell(row=r, column=6, value=f"=AVERAGE({sn}!E4:E103)").number_format = "0.0%"
        ws_res.cell(row=r, column=7, value=f"=F{r}-$F$27").number_format = "+0.0%;-0.0%;0.0%"
        ws_res.cell(row=r, column=8, value=f"=AVERAGE({sn}!F4:F103)").number_format = "0.0%"
        ws_res.cell(row=r, column=9, value=f"=AVERAGE({sn}!B4:B103)").number_format = "0.00"
        ws_res.cell(row=r, column=10, value=f"=AVERAGE({sn}!C4:C103)").number_format = "0.00"
        ws_res.cell(row=r, column=11, value=f"=MIN({sn}!B4:B103)").number_format = "0.00"
        ws_res.cell(row=r, column=12, value=f"=MAX({sn}!B4:B103)").number_format = "0.00"
        mode_col = get_column_letter(4 + i)  # D..J pada tabel Bagian D (baris 55..73)
        ws_res.cell(
            row=r,
            column=13,
            value=f'=INDEX($A$55:$A$73,MATCH(MAX({mode_col}$55:{mode_col}$73),{mode_col}$55:{mode_col}$73,0))&" hari ("&TEXT(MAX({mode_col}$55:{mode_col}$73)/$B$9,"0%")&")"',
        ).number_format = "@"

        record_cache("Hasil_dan_Perbandingan", f"A{r}", sc["code"])
        record_cache("Hasil_dan_Perbandingan", f"B{r}", sc["name"])
        record_cache("Hasil_dan_Perbandingan", f"C{r}", sc["x_desc"])
        record_cache("Hasil_dan_Perbandingan", f"D{r}", sr["t_det"])
        record_cache("Hasil_dan_Perbandingan", f"E{r}", sr["p_ontime"])
        record_cache("Hasil_dan_Perbandingan", f"F{r}", sr["p_late5"])
        record_cache("Hasil_dan_Perbandingan", f"G{r}", sr["p_late5"] - s0["p_late5"])
        record_cache("Hasil_dan_Perbandingan", f"H{r}", sr["p_late10"])
        record_cache("Hasil_dan_Perbandingan", f"I{r}", sr["avg_selesai"])
        record_cache("Hasil_dan_Perbandingan", f"J{r}", sr["avg_delay"])
        record_cache("Hasil_dan_Perbandingan", f"K{r}", sr["min_selesai"])
        record_cache("Hasil_dan_Perbandingan", f"L{r}", sr["max_selesai"])
        record_cache("Hasil_dan_Perbandingan", f"M{r}", sr["mode_str"])

        style_range_row(ws_res, r, 1, 13, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_res.cell(row=r, column=1).font = F_BOLD
        ws_res.cell(row=r, column=2).alignment = AL_LEFT
        ws_res.cell(row=r, column=3).alignment = AL_LEFT
        ws_res.cell(row=r, column=6).font = F_BOLD
        if i == 0:
            ws_res.cell(row=r, column=1).fill = FILL_HDR
            ws_res.cell(row=r, column=6).fill = FILL_HDR
        elif sr["p_late5"] > s0["p_late5"] + 0.001:
            ws_res.cell(row=r, column=6).fill = FILL_BAD
            ws_res.cell(row=r, column=6).font = F_BAD
        elif sr["p_late5"] < s0["p_late5"] - 0.001:
            ws_res.cell(row=r, column=6).fill = FILL_OK
            ws_res.cell(row=r, column=6).font = F_OK
        ws_res.row_dimensions[r].height = 22

    # --- BAGIAN C: Validasi Otomatis Model (rows 35..42) ---
    ws_res["A35"] = "C. Validasi Otomatis Model (6 Pemeriksaan Portabel)"
    ws_res.merge_cells("A35:F35")
    style_range_row(ws_res, 35, 1, 6, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    ws_res.cell(row=36, column=1, value="No")
    ws_res.cell(row=36, column=2, value="Pemeriksaan")
    ws_res.merge_cells("B36:E36")
    ws_res.cell(row=36, column=6, value="Status")
    style_range_row(ws_res, 36, 1, 6, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_res.cell(row=36, column=2).alignment = AL_LEFT

    checks = [
        (
            "Semua 7 skenario memiliki tepat 100 iterasi (100 universe).",
            "=IF(AND(COUNT(Sim_S0_Baseline!B4:B103)=100,COUNT(Sim_S1a_DevOps1!B4:B103)=100,COUNT(Sim_S1b_Backend1!B4:B103)=100,COUNT(Sim_S2a_CR_5pct!B4:B103)=100,COUNT(Sim_S2b_CR_25pct!B4:B103)=100,COUNT(Sim_S3a_Mitigasi_Kuat!B4:B103)=100,COUNT(Sim_S3b_Tanpa_Mitigasi!B4:B103)=100),\"LULUS\",\"GAGAL\")",
            all(len(sim_results[sc["code"]]["rows"]) == 100 for sc in SCENARIOS),
        ),
        (
            "% Tepat Waktu + % Terlambat = 100% di seluruh 7 skenario.",
            '=IF(SUMPRODUCT(ABS((E27:E33+F27:F33)-1))<0.0001,"LULUS","GAGAL")',
            all(abs((sim_results[sc["code"]]["p_ontime"] + sim_results[sc["code"]]["p_late5"]) - 1.0) < 1e-4 for sc in SCENARIOS),
        ),
        (
            "Nilai Min ≤ Rata-rata ≤ Maks di seluruh 7 skenario.",
            '=IF(AND(SUMPRODUCT((K27:K33<=I27:I33)*1)=7,SUMPRODUCT((I27:I33<=L27:L33)*1)=7),"LULUS","GAGAL")',
            all(sim_results[sc["code"]]["min_selesai"] <= sim_results[sc["code"]]["avg_selesai"] <= sim_results[sc["code"]]["max_selesai"] for sc in SCENARIOS),
        ),
        (
            "Probabilitas eskalasi P(>10% T) ≤ P(>5% T) di seluruh 7 skenario.",
            '=IF(SUMPRODUCT((H27:H33<=F27:F33)*1)=7,"LULUS","GAGAL")',
            all(sim_results[sc["code"]]["p_late10"] <= sim_results[sc["code"]]["p_late5"] for sc in SCENARIOS),
        ),
        (
            "Monotonisitas Change Request: P(S2a CR 5%) ≤ P(S0 10%) ≤ P(S2b CR 25%).",
            '=IF(AND(F30<=F27,F27<=F31),"LULUS","GAGAL")',
            sim_results["S2a"]["p_late5"] <= sim_results["S0"]["p_late5"] <= sim_results["S2b"]["p_late5"],
        ),
        (
            "Monotonisitas Mitigasi Risiko: P(S3a f=0,2) ≤ P(S0 f=0,4) ≤ P(S3b f=1,0).",
            '=IF(AND(F32<=F27,F27<=F33),"LULUS","GAGAL")',
            sim_results["S3a"]["p_late5"] <= sim_results["S0"]["p_late5"] <= sim_results["S3b"]["p_late5"],
        ),
    ]
    for idx, (desc, f_chk, passed) in enumerate(checks):
        r = 37 + idx
        ws_res.cell(row=r, column=1, value=idx + 1)
        ws_res.cell(row=r, column=2, value=desc)
        ws_res.merge_cells(f"B{r}:E{r}")
        cs = ws_res.cell(row=r, column=6, value=f_chk)
        txt = "LULUS" if passed else "GAGAL"
        record_cache("Hasil_dan_Perbandingan", f"F{r}", txt)
        style_range_row(ws_res, r, 1, 6, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_res.cell(row=r, column=2).alignment = AL_LEFT
        cs.fill = FILL_OK if passed else FILL_BAD
        cs.font = F_OK if passed else F_BAD
        ws_res.row_dimensions[r].height = 20

    # Chart 2: Perbandingan P(>5% T) & P(>10% T) Antar-Skenario (placed at G35:M49)
    ch2 = BarChart()
    ch2.type = "col"
    ch2.grouping = "clustered"
    ch2.title = "Perbandingan Probabilitas Keterlambatan Antar-Skenario"
    ch2.y_axis.title = "Probabilitas"
    ch2.y_axis.number_format = "0%"
    ch2.y_axis.scaling.min = 0
    ch2.y_axis.scaling.max = 1
    d5 = Reference(ws_res, min_col=6, min_row=26, max_row=33)
    d10 = Reference(ws_res, min_col=8, min_row=26, max_row=33)
    cats2 = Reference(ws_res, min_col=1, min_row=27, max_row=33)
    ch2.add_data(d5, titles_from_data=True)
    ch2.add_data(d10, titles_from_data=True)
    ch2.set_categories(cats2)
    ch2.series[0].graphicalProperties.solidFill = "C0504D"
    ch2.series[1].graphicalProperties.solidFill = "F79646"
    ch2.width = 16.5
    ch2.height = 8.0
    ws_res.add_chart(ch2, "G35")

    # --- BAGIAN D: Tabel Bantu Distribusi Frekuensi 3-Hari per Skenario (rows 53..74) ---
    ws_res["A53"] = "D. Distribusi Frekuensi 3-Hari per Skenario (Tabel Bantu Rumus Hidup Modus Kolom M)"
    ws_res.merge_cells("A53:J53")
    style_range_row(ws_res, 53, 1, 10, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    ws_res.row_dimensions[53].height = 22

    d_hdr = ["Rentang (hari)", "Batas Bawah", "Batas Atas"] + [sc["code"] for sc in SCENARIOS]
    for ci, h in enumerate(d_hdr, 1):
        ws_res.cell(row=54, column=ci, value=h)
    style_range_row(ws_res, 54, 1, 10, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_res.row_dimensions[54].height = 22

    bins_d = [(f"{b}–{b + 3}", float(b), float(b + 3)) for b in range(131, 185, 3)]  # 18 kelas: 131–134 s.d. 182–185
    bins_d.append(("> 185", 185.0, 999.0))  # kelas ke-19 (baris 73)

    for b_idx, (lbl, lo, hi) in enumerate(bins_d):
        r = 55 + b_idx
        ws_res.cell(row=r, column=1, value=lbl)
        ws_res.cell(row=r, column=2, value=lo).number_format = "0"
        ws_res.cell(row=r, column=3, value=hi).number_format = "0"
        for s_idx, sc in enumerate(SCENARIOS):
            col_c = 4 + s_idx
            sn = sc["sheet"]
            vals = [row["selesai"] for row in sim_results[sc["code"]]["rows"]]
            if b_idx < len(bins_d) - 1:
                f_cnt = f'=COUNTIFS({sn}!$B$4:$B$103,">="&$B{r},{sn}!$B$4:$B$103,"<"&$C{r})'
                cnt = sum(1 for v in vals if lo <= v < hi)
            else:
                f_cnt = f'=COUNTIFS({sn}!$B$4:$B$103,">="&$B{r})'
                cnt = sum(1 for v in vals if v >= lo)
            ws_res.cell(row=r, column=col_c, value=f_cnt).number_format = "0"
            record_cache("Hasil_dan_Perbandingan", f"{get_column_letter(col_c)}{r}", cnt)
        style_range_row(ws_res, r, 1, 10, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_res.row_dimensions[r].height = 18

    ws_res.cell(row=74, column=1, value="Total")
    for s_idx in range(len(SCENARIOS)):
        col_c = 4 + s_idx
        col_l = get_column_letter(col_c)
        ws_res.cell(row=74, column=col_c, value=f"=SUM({col_l}55:{col_l}73)").number_format = "0"
        record_cache("Hasil_dan_Perbandingan", f"{col_l}74", N_ITER)
    style_range_row(ws_res, 74, 1, 10, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)
    ws_res.row_dimensions[74].height = 20

    res_widths = [
        ("A", 36), ("B", 24), ("C", 34), ("D", 13), ("E", 14),
        ("F", 15), ("G", 13), ("H", 14), ("I", 13), ("J", 12),
        ("K", 12), ("L", 12), ("M", 18),
    ]
    for col, w in res_widths:
        ws_res.column_dimensions[col].width = w
    ws_res.freeze_panes = "A4"

    # Save first via openpyxl, then inject cached values & fullCalcOnLoad=1
    OUT_XLSX.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT_XLSX)
    inject_cached_values(OUT_XLSX, cache_map)

    size_kb = OUT_XLSX.stat().st_size / 1024.0
    print(f"BUILT: {OUT_XLSX} ({size_kb:.1f} KB)")
    print(f"Baseline S0 (T={t_plan}): P(>5%T)={s0['p_late5']*100:.1f}%, P(<=5%T)={s0['p_ontime']*100:.1f}%, Min-Max={s0['min_selesai']:.2f}-{s0['max_selesai']:.2f}, Modus={s0['mode_str']}")
    for sc in SCENARIOS:
        sr = sim_results[sc["code"]]
        print(f"  {sc['code']:3s} | det={sr['t_det']:3.0f}h | P(>5%T)={sr['p_late5']*100:5.1f}% | P(>10%T)={sr['p_late10']*100:5.1f}% | Avg={sr['avg_selesai']:6.2f}h | {sr['min_selesai']:6.2f}-{sr['max_selesai']:6.2f} | {sr['mode_str']}")
    print("Checks:", ["LULUS" if c[2] else "GAGAL" for c in checks])


if __name__ == "__main__":
    build_workbook()
