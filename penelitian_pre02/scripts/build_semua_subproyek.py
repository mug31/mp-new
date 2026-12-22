#!/usr/bin/env python3
"""Generator terpadu PRE-02 untuk seluruh 8 subproyek (P-FNE-01 s.d. P-FNE-08).

Menghasilkan:
  - 8 workbook simulasi rinci (100% rumus hidup portabel Excel/ONLYOFFICE/LibreOffice/Sheets):
      spreadsheet/PRE-02_Simulasi_P01.xlsx .. PRE-02_Simulasi_P08.xlsx
  - 1 workbook rekap eksekutif lintas 8 subproyek:
      spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx

Fitur sesuai revisi bimbingan Pak Yaqin (mp-new-01.m4a):
  - Variasi bertingkat sumber daya (1, 2, 3 orang / tim) per subproyek.
  - Peluang CR & faktor mitigasi risiko f berbasis RENTANG ACAK per iterasi:
      CR Rendah: 0%–5%, Baseline S0: 10%, CR Tinggi: 20%–25%
      Mitigasi Kuat: 10%–20% (0,10–0,20), Baseline S0: 40% (0,40), Minim Mitigasi: 80%–100% (0,80–1,00)
  - Common Random Numbers (saklar Parameter_Skenario!C6: 1=Beku, 0=RAND hidup).
  - ONLYOFFICE safe: B10 = =B9-B11, Modus kolom M 100% rumus hidup dari tabel Bagian D.
  - Pasca-proses XML: cached values (<v>) eksak + fullCalcOnLoad="1".
"""

from __future__ import annotations

import math
import os
import random
import statistics
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent.parent
SRC_DIR = ROOT / "spreadsheet" / "arsip_lama" / "versi_v2_rumus"
OUT_DIR = ROOT / "spreadsheet"

N_ITER = 100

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

# Pemetaan domain 1-ke-1 seluruh 8 subproyek (148 risiko -> aktivitas terdampak yang relevan)
RISK_TARGET_MAPS = {
    1: {
        "R-001": "A34",
        "R-002": "A16",
        "R-003": "A08",
        "R-004": "A12",
        "R-005": "A02",
        "R-006": "A09",
        "R-007": "A07",
        "R-008": "A11",
        "R-010": "A20",
        "R-013": "A37",
        "R-014": "A35",
        "R-015": "A36",
        "R-016": "A18",
        "R-017": "A21",
        "R-018": "A24",
        "R-019": "A01",
        "R-020": "A23",
    },
    2: {
        "R-001": "2.4.1",   # Keterlambatan P-FNE-01 -> Integration dengan IAM Service (CRIT, 3h)
        "R-003": "5.3.2",   # Turnover tim kunci -> BFF Implementation (CRIT, 4h)
        "R-004": "5.2.4",   # Integrasi event-driven gagal -> Event Consumers (CRIT, 3h)
        "R-005": "6.3.1",   # Database performance issue -> Load Testing (CRIT, 3h)
        "R-006": "6.5.2",   # User tidak tersedia UAT -> UAT Execution (CRIT, 5h)
        "R-007": "7.2.1",   # Cloud infrastructure issue -> Infrastructure Provisioning (CRIT, 3h)
        "R-008": "1.1.5",   # Perubahan regulasi pertanian -> Penyusunan PMP (CRIT, 5h)
        "R-009": "3.2.5.1", # Kompleksitas data pertanian -> Record Cultivation Activity (CRIT, 3h)
        "R-010": "5.4.3",   # Mobile offline sync failure -> End-to-End Testing (CRIT, 3h)
    },
    3: {
        "TEC-001": "A06", "TEC-002": "A13", "TEC-003": "A02", "MGT-001": "A04",
        "TEC-004": "A08", "ORG-001": "A04", "TEC-005": "A16", "ORG-002": "A03",
        "EXT-001": "A05", "MGT-006": "A13", "TEC-006": "A14", "ORG-003": "A02",
        "EXT-002": "A03", "ORG-004": "A10", "EXT-003": "A16", "MGT-004": "A15",
        "ORG-005": "A11", "ORG-006": "A15", "TEC-007": "A12", "MGT-005": "A10",
        "EXT-004": "A09", "EXT-005": "A01",
    },
    4: {
        "R-01": "M3", "R-02": "M3", "R-03": "M2", "R-04": "M5", "R-05": "M5",
        "R-06": "M4", "R-08": "M3", "R-10": "M3", "R-11": "M4", "R-12": "M3",
        "R-13": "M7", "R-14": "M2", "R-15": "M3", "R-16": "M4", "R-17": "M6",
        "R-18": "M4", "R-19": "M2", "R-20": "M6",
    },
    5: {
        "R-001": "S8", "R-002": "S4", "R-003": "S5", "R-004": "S7", "R-005": "M10",
        "R-006": "S1", "R-007": "S6", "R-008": "S2", "R-009": "S8", "R-010": "S0",
        "R-012": "S8", "R-013": "S1", "R-014": "S3", "R-015": "M8", "R-016": "M9",
        "R-023": "S4", "R-024": "S3", "R-025": "S2", "R-026": "S5", "R-027": "S6",
        "R-028": "S9", "R-029": "M10", "R-030": "M9", "R-031": "S7", "R-032": "S0",
        "R-033": "M11", "R-034": "S3", "R-035": "S6", "R-036": "S9",
    },
    6: {
        "R-001": "M3", "R-002": "M7", "R-003": "M5", "R-004": "M8", "R-005": "M4",
        "R-006": "M1", "R-008": "M4", "R-010": "M3", "R-011": "M2", "R-012": "M9",
        "R-013": "M10", "R-015": "M7", "R-016": "M10",
    },
    7: {
        "R-TECH-001": "6.8", "R-TECH-002": "5.9", "R-TECH-003": "5.11",
        "R-TECH-004": "3.13", "R-TECH-005": "6.10", "R-MGMT-002": "1.5",
        "R-MGMT-004": "1.2", "R-ORG-001": "7.5", "R-EXT-001": "2.1",
        "R-EXT-002": "6.12", "R-DATA-001": "2.6", "R-DATA-002": "2.4",
    },
    8: {
        "R-001": "ACT-008", "R-005": "ACT-107", "R-006": "ACT-005", "R-030": "ACT-023",
        "R-003": "ACT-047", "R-004": "ACT-035", "R-002": "ACT-012", "R-009": "ACT-030",
        "R-011": "ACT-047", "R-015": "ACT-070", "R-016": "ACT-004", "R-007": "ACT-004",
        "R-008": "ACT-024", "R-010": "ACT-066", "R-012": "ACT-066", "R-013": "ACT-075",
        "R-017": "ACT-008", "R-021": "ACT-024", "R-022": "ACT-109", "R-014": "ACT-019",
        "R-018": "ACT-035", "R-019": "ACT-075", "R-020": "ACT-030", "R-023": "ACT-107",
        "R-027": "ACT-116", "R-028": "ACT-109", "R-029": "ACT-114", "R-031": "ACT-086",
    },
}

SUBPROJECT_META = {
    1: {
        "code": "P-FNE-01",
        "title": "Foundation & Core Platform",
        "pmp": "PMP-01",
        "seed": 202601,
        "pool_roles": {},
        "bin_width": 3,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Normal)", "x_desc": "Resource penuh (16 org), CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (16 org)", "group": "baseline"},
            {"code": "R1_DevOps1", "sheet": "Sim_R1_DevOps1", "name": "DevOps = 1 orang", "x_desc": "DevOps dibatasi 1 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"DevOps": 1}, "cap_lbl": "DevOps=1 (14 org)", "group": "resource_devops"},
            {"code": "R1_DevOps2", "sheet": "Sim_R1_DevOps2", "name": "DevOps = 2 orang", "x_desc": "DevOps dibatasi 2 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"DevOps": 2}, "cap_lbl": "DevOps=2 (15 org)", "group": "resource_devops"},
            {"code": "R2_Backend1", "sheet": "Sim_R2_Backend1", "name": "Backend = 1 orang", "x_desc": "Backend dibatasi 1 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Backend": 1}, "cap_lbl": "Backend=1 (12 org)", "group": "resource_backend"},
            {"code": "R2_Backend2", "sheet": "Sim_R2_Backend2", "name": "Backend = 2 orang", "x_desc": "Backend dibatasi 2 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Backend": 2}, "cap_lbl": "Backend=2 (13 org)", "group": "resource_backend"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, resource penuh, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (16 org)", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, resource penuh, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (16 org)", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, resource penuh, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {}, "cap_lbl": "Penuh (16 org)", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, resource penuh, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {}, "cap_lbl": "Penuh (16 org)", "group": "risk"},
        ],
        "extra_refs": [
            ("R1_DevOps3", "DevOps = 3 orang (= S0)", "Rujukan kapasitas penuh DevOps=3 (sama dengan S0)", "S0", "resource_devops"),
            ("R2_Backend3", "Backend = 3+ orang (= S0)", "Rujukan kapasitas penuh Backend=3–5 (sama dengan S0)", "S0", "resource_backend"),
        ],
    },
    2: {
        "code": "P-FNE-02",
        "title": "Core Agricultural Operations",
        "pmp": "PMP-02",
        "seed": 202602,
        "pool_roles": {},
        "bin_width": 3,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Normal)", "x_desc": "Resource penuh (BE 4, QA 2), CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (15 org)", "group": "baseline"},
            {"code": "R1_Backend1", "sheet": "Sim_R1_Backend1", "name": "Backend = 1 orang", "x_desc": "Backend dibatasi 1 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Backend": 1}, "cap_lbl": "Backend=1 (12 org)", "group": "resource_backend"},
            {"code": "R1_Backend2", "sheet": "Sim_R1_Backend2", "name": "Backend = 2 orang", "x_desc": "Backend dibatasi 2 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Backend": 2}, "cap_lbl": "Backend=2 (13 org)", "group": "resource_backend"},
            {"code": "R1_Backend3", "sheet": "Sim_R1_Backend3", "name": "Backend = 3 orang", "x_desc": "Backend dibatasi 3 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Backend": 3}, "cap_lbl": "Backend=3 (14 org)", "group": "resource_backend"},
            {"code": "R2_QA1", "sheet": "Sim_R2_QA1", "name": "QA = 1 orang", "x_desc": "QA dibatasi 1 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"QA": 1}, "cap_lbl": "QA=1 (14 org)", "group": "resource_qa"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, resource penuh, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (15 org)", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, resource penuh, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (15 org)", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, resource penuh, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {}, "cap_lbl": "Penuh (15 org)", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, resource penuh, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {}, "cap_lbl": "Penuh (15 org)", "group": "risk"},
        ],
        "extra_refs": [],
    },
    3: {
        "code": "P-FNE-03",
        "title": "Supply Chain & Procurement",
        "pmp": "PMP-03",
        "seed": 202603,
        "pool_roles": {},
        "bin_width": 5,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Tim Scrum = 1)", "x_desc": "1 Tim Scrum (normal PMP-03), CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "baseline"},
            {"code": "R1_Tim2", "sheet": "Sim_R1_Tim2", "name": "Tim Scrum = 2 tim", "x_desc": "2 Tim Scrum paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 2}, "cap_lbl": "Tim Scrum=2", "group": "resource_tim"},
            {"code": "R1_Tim3", "sheet": "Sim_R1_Tim3", "name": "Tim Scrum = 3 tim", "x_desc": "3 Tim Scrum paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 3}, "cap_lbl": "Tim Scrum=3", "group": "resource_tim"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, 1 Tim Scrum, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, 1 Tim Scrum, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, 1 Tim Scrum, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, 1 Tim Scrum, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "risk"},
        ],
        "extra_refs": [],
    },
    4: {
        "code": "P-FNE-04",
        "title": "Production & Manufacturing",
        "pmp": "PMP-04",
        "seed": 202604,
        "pool_roles": {},
        "bin_width": 6,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Tim Scrum = 1)", "x_desc": "1 Tim Scrum (normal PMP-04), CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "baseline"},
            {"code": "R1_Tim2", "sheet": "Sim_R1_Tim2", "name": "Tim Scrum = 2 tim", "x_desc": "2 Tim Scrum paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 2}, "cap_lbl": "Tim Scrum=2", "group": "resource_tim"},
            {"code": "R1_Tim3", "sheet": "Sim_R1_Tim3", "name": "Tim Scrum = 3 tim", "x_desc": "3 Tim Scrum paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 3}, "cap_lbl": "Tim Scrum=3", "group": "resource_tim"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, 1 Tim Scrum, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, 1 Tim Scrum, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, 1 Tim Scrum, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, 1 Tim Scrum, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "risk"},
        ],
        "extra_refs": [],
    },
    5: {
        "code": "P-FNE-05",
        "title": "Commerce, Sales & Logistics",
        "pmp": "PMP-05",
        "seed": 202605,
        "pool_roles": {},
        "bin_width": 3,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Tim Scrum = 1)", "x_desc": "1 Tim Scrum (normal PMP-05), CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "baseline"},
            {"code": "R1_Tim2", "sheet": "Sim_R1_Tim2", "name": "Tim Scrum = 2 tim", "x_desc": "2 Tim Scrum paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 2}, "cap_lbl": "Tim Scrum=2", "group": "resource_tim"},
            {"code": "R1_Tim3", "sheet": "Sim_R1_Tim3", "name": "Tim Scrum = 3 tim", "x_desc": "3 Tim Scrum paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 3}, "cap_lbl": "Tim Scrum=3", "group": "resource_tim"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, 1 Tim Scrum, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, 1 Tim Scrum, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, 1 Tim Scrum, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, 1 Tim Scrum, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {"Tim Scrum": 1}, "cap_lbl": "Tim Scrum=1", "group": "risk"},
        ],
        "extra_refs": [],
    },
    6: {
        "code": "P-FNE-06",
        "title": "Finance & HCM",
        "pmp": "PMP-06",
        "seed": 202606,
        "pool_roles": {},
        "bin_width": 3,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Tim Inti = 1)", "x_desc": "1 Tim Inti (normal PMP-06), CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Inti": 1}, "cap_lbl": "Tim Inti=1", "group": "baseline"},
            {"code": "R1_Tim2", "sheet": "Sim_R1_Tim2", "name": "Tim Inti = 2 tim", "x_desc": "2 Tim Inti paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Inti": 2}, "cap_lbl": "Tim Inti=2", "group": "resource_tim"},
            {"code": "R1_Tim3", "sheet": "Sim_R1_Tim3", "name": "Tim Inti = 3 tim", "x_desc": "3 Tim Inti paralel, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Inti": 3}, "cap_lbl": "Tim Inti=3", "group": "resource_tim"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, 1 Tim Inti, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Inti": 1}, "cap_lbl": "Tim Inti=1", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, 1 Tim Inti, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {"Tim Inti": 1}, "cap_lbl": "Tim Inti=1", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, 1 Tim Inti, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {"Tim Inti": 1}, "cap_lbl": "Tim Inti=1", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, 1 Tim Inti, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {"Tim Inti": 1}, "cap_lbl": "Tim Inti=1", "group": "risk"},
        ],
        "extra_refs": [],
    },
    7: {
        "code": "P-FNE-07",
        "title": "Intelligence & Decision Platform",
        "pmp": "PMP-07",
        "seed": 202607,
        "pool_roles": {},
        "bin_width": 3,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Normal)", "x_desc": "Resource penuh (BE 3, DE 3), CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (18 org)", "group": "baseline"},
            {"code": "R1_Backend1", "sheet": "Sim_R1_Backend1", "name": "Backend = 1 orang", "x_desc": "Backend dibatasi 1 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Backend": 1}, "cap_lbl": "Backend=1 (16 org)", "group": "resource_backend"},
            {"code": "R1_Backend2", "sheet": "Sim_R1_Backend2", "name": "Backend = 2 orang", "x_desc": "Backend dibatasi 2 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Backend": 2}, "cap_lbl": "Backend=2 (17 org)", "group": "resource_backend"},
            {"code": "R2_DataEng1", "sheet": "Sim_R2_DataEng1", "name": "Data Engineer = 1 orang", "x_desc": "Data Engineer dibatasi 1 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Data Engineer": 1}, "cap_lbl": "DataEng=1 (16 org)", "group": "resource_de"},
            {"code": "R2_DataEng2", "sheet": "Sim_R2_DataEng2", "name": "Data Engineer = 2 orang", "x_desc": "Data Engineer dibatasi 2 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"Data Engineer": 2}, "cap_lbl": "DataEng=2 (17 org)", "group": "resource_de"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, resource penuh, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (18 org)", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, resource penuh, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Penuh (18 org)", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, resource penuh, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {}, "cap_lbl": "Penuh (18 org)", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, resource penuh, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {}, "cap_lbl": "Penuh (18 org)", "group": "risk"},
        ],
        "extra_refs": [
            ("R1_Backend3", "Backend = 3 orang (= S0)", "Rujukan kapasitas penuh Backend=3 (sama dengan S0)", "S0", "resource_backend"),
            ("R2_DataEng3", "Data Engineer = 3 orang (= S0)", "Rujukan kapasitas penuh DataEng=3 (sama dengan S0)", "S0", "resource_de"),
        ],
    },
    8: {
        "code": "P-FNE-08",
        "title": "Advanced & Autonomous Enterprise",
        "pmp": "PMP-08",
        "seed": 202608,
        "pool_roles": {
            "IoT Eng 1": "IoT Eng",
            "IoT Eng 2": "IoT Eng",
            "Twin Eng 1": "Twin Eng",
            "Twin Eng 2": "Twin Eng",
            "Auto Eng 1": "Auto Eng",
            "Auto Eng 2": "Auto Eng",
        },
        "bin_width": 2,
        "scenarios": [
            {"code": "S0", "sheet": "Sim_S0_Baseline", "name": "Baseline (Pool Teknis = 2)", "x_desc": "IoT/Twin/Auto masing-masing 2 org, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Pool=2 (21 org)", "group": "baseline"},
            {"code": "R1_Eng1", "sheet": "Sim_R1_Eng1", "name": "Pool Teknis = 1 orang", "x_desc": "IoT/Twin/Auto dibatasi 1 org/pool, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"IoT Eng": 1, "Twin Eng": 1, "Auto Eng": 1}, "cap_lbl": "Pool=1 (18 org)", "group": "resource_eng"},
            {"code": "R1_Eng3", "sheet": "Sim_R1_Eng3", "name": "Pool Teknis = 3 orang", "x_desc": "IoT/Twin/Auto ditambah jadi 3 org/pool, CR 10%, f=0,40", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.40, "f_max": 0.40, "cap": {"IoT Eng": 3, "Twin Eng": 3, "Auto Eng": 3}, "cap_lbl": "Pool=3 (24 org)", "group": "resource_eng"},
            {"code": "CR_Rendah", "sheet": "Sim_CR_Rendah", "name": "CR Rendah (0%–5%)", "x_desc": "Peluang CR acak 0%–5%, Pool=2, f=0,40", "cr_min": 0.00, "cr_max": 0.05, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Pool=2 (21 org)", "group": "cr"},
            {"code": "CR_Tinggi", "sheet": "Sim_CR_Tinggi", "name": "CR Tinggi (20%–25%)", "x_desc": "Peluang CR acak 20%–25%, Pool=2, f=0,40", "cr_min": 0.20, "cr_max": 0.25, "f_min": 0.40, "f_max": 0.40, "cap": {}, "cap_lbl": "Pool=2 (21 org)", "group": "cr"},
            {"code": "Mit_Kuat", "sheet": "Sim_Mit_Kuat", "name": "Mitigasi Kuat (10%–20%)", "x_desc": "Faktor risiko f acak 0,10–0,20, Pool=2, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.10, "f_max": 0.20, "cap": {}, "cap_lbl": "Pool=2 (21 org)", "group": "risk"},
            {"code": "Mit_Lemah", "sheet": "Sim_Mit_Lemah", "name": "Minim Mitigasi (80%–100%)", "x_desc": "Faktor risiko f acak 0,80–1,00, Pool=2, CR 10%", "cr_min": 0.10, "cr_max": 0.10, "f_min": 0.80, "f_max": 1.00, "cap": {}, "cap_lbl": "Pool=2 (21 org)", "group": "risk"},
        ],
        "extra_refs": [],
    },
}

# Styling palette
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


def style_row(ws, row_idx, c_start, c_end, font=F_BODY, fill=None, border=BORDER_CELL, align=None):
    for c in range(c_start, c_end + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = font
        if fill is not None:
            cell.fill = fill
        if border is not None:
            cell.border = border
        if align is not None:
            cell.alignment = align


def parse_req_str(req_str: str, pool_roles: dict[str, str]) -> list[tuple[str, int]]:
    """Parse string 'Backend:2;QA:1' menjadi list [(role, count), ...]."""
    if not req_str or req_str.strip() == "-":
        return []
    agg: dict[str, int] = {}
    for part in req_str.split(";"):
        part = part.strip()
        if not part:
            continue
        if ":" in part:
            role_raw, cnt_raw = part.split(":", 1)
            role = role_raw.strip()
            cnt = int(float(cnt_raw.strip()))
        else:
            role, cnt = part, 1
        role = pool_roles.get(role, role)
        agg[role] = agg.get(role, 0) + cnt
    return list(agg.items())


def load_subproject(idx: int):
    meta = SUBPROJECT_META[idx]
    pool_roles = meta["pool_roles"]
    src_path = SRC_DIR / f"PRE-02_simulasi_rumus_P0{idx}_50iterasi.xlsx"
    wb = openpyxl.load_workbook(src_path, read_only=True, data_only=True)

    ws_a = wb["Aktivitas"]
    activities = []
    for r in ws_a.iter_rows(min_row=4, values_only=True):
        if r[0] and r[1] and isinstance(r[2], (int, float)):
            aid = str(r[0]).strip()
            dur = float(r[2])
            pred_raw = str(r[3]).strip() if r[3] else ""
            preds = [p.strip() for p in pred_raw.split(";") if p.strip() and p.strip() != "-"]
            req_str = str(r[6]).strip() if r[6] else ""
            reqs = parse_req_str(req_str, pool_roles)
            activities.append(
                {
                    "id": aid,
                    "name": str(r[1]).strip(),
                    "dur": int(dur) if dur.is_integer() else dur,
                    "preds": preds,
                    "pred_str": ";".join(preds) if preds else "-",
                    "req_str": req_str,
                    "reqs": reqs,
                }
            )
        elif activities:
            break

    ws_r = wb["Resource"]
    resources = []
    for r in ws_r.iter_rows(min_row=4, values_only=True):
        if r[0] and r[1]:
            role_raw = str(r[1]).strip()
            role = pool_roles.get(role_raw, role_raw)
            resources.append(
                {
                    "person": str(r[0]).strip(),
                    "role": role,
                    "start_day": int(r[2]) if isinstance(r[2], (int, float)) else 1,
                    "end_day": int(r[3]) if isinstance(r[3], (int, float)) else None,
                    "source": str(r[4]).strip() if r[4] else meta["pmp"],
                }
            )
        elif resources:
            break

    ws_rk = wb["Risiko"]
    risks = []
    act_ids = {a["id"] for a in activities}
    rmap = RISK_TARGET_MAPS[idx]
    for r in ws_rk.iter_rows(min_row=4, values_only=True):
        if r[0] and r[1] and isinstance(r[2], (int, float)):
            rid = str(r[0]).strip()
            if rid not in rmap:
                raise ValueError(f"Risiko {rid} pada P-FNE-0{idx} belum memiliki pemetaan aktivitas di RISK_TARGET_MAPS.")
            target = rmap[rid]
            if target not in act_ids:
                raise ValueError(f"Target aktivitas {target} untuk risiko {rid} pada P-FNE-0{idx} tidak ditemukan.")
            risks.append(
                {
                    "id": rid,
                    "name": str(r[1]).strip(),
                    "prob": float(r[2]),
                    "level": int(r[3]),
                    "source": str(r[5]).strip() if len(r) > 5 and r[5] else f"{meta['pmp']} Risk Register",
                    "target": target,
                }
            )
        elif risks:
            break

    wb.close()
    return activities, resources, risks


def compute_fcfs_multi(activities, resources, cap_map: dict[str, int]):
    """Penjadwalan FCFS multi-role & multi-orang.

    Jika kapasitas role < jumlah yang diminta aktivitas (mis. Backend=1 pada kebutuhan Backend:2),
    alokasikan semua personel tersedia dan terapkan faktor durasi efektif = count / avail.
    """
    by_role: dict[str, list[dict]] = {}
    for res in resources:
        by_role.setdefault(res["role"], []).append(res)

    slots: dict[str, list[list]] = {}
    active_people: set[str] = set()
    for role, lst in by_role.items():
        k = cap_map.get(role, len(lst))
        if k <= len(lst):
            chosen = lst[:k]
        else:
            chosen = list(lst) + [
                {
                    "person": f"{role} Extra {m - len(lst) + 1}",
                    "role": role,
                    "start_day": lst[0]["start_day"],
                }
                for m in range(len(lst), k)
            ]
        slots[role] = [[c["person"], c["start_day"], c["start_day"] - 1, None] for c in chosen]
        for c in chosen:
            active_people.add(c["person"])

    # Pastikan semua role yang dibutuhkan aktivitas tersedia
    for a in activities:
        for role, _ in a["reqs"]:
            if role not in slots:
                k = cap_map.get(role, 1)
                slots[role] = [[f"{role} {m + 1}", 1, 0, None] for m in range(k)]

    # Build topological order with earliest-start discrete-event FCFS tie-breaking
    act_order = {a["id"]: i for i, a in enumerate(activities)}
    fin: dict[str, float] = {}
    plan: dict[str, dict] = {}
    remaining = list(activities)
    while remaining:
        ready = [a for a in remaining if all(p in fin for p in a["preds"])]
        if not ready:
            raise RuntimeError("Ketergantungan siklis terdeteksi pada daftar aktivitas.")

        def _ready_key(act):
            rd_i = max((fin[p] for p in act["preds"]), default=0) + 1
            st_i = rd_i
            for role, need in act["reqs"]:
                rs = slots[role]
                avail = sorted(max(rd_i, s[2] + 1) for s in rs)
                st_i = max(st_i, avail[min(need, len(rs)) - 1])
            return (st_i, rd_i, act_order[act["id"]])

        ready.sort(key=_ready_key)
        a = ready[0]
        rd = max((fin[p] for p in a["preds"]), default=0) + 1

        chosen_entries = []
        dur_mult = 1.0
        for role, need in a["reqs"]:
            rs = slots[role]
            avail_n = len(rs)
            take = min(need, avail_n)
            if avail_n < need:
                dur_mult = max(dur_mult, need / avail_n)
            # Pilih `take` personel paling cepat bebas
            order = sorted(range(avail_n), key=lambda i: (max(rd, rs[i][2] + 1), i))
            for i in order[:take]:
                chosen_entries.append((role, i, rs[i]))

        if chosen_entries:
            start = max([rd] + [ent[2][2] + 1 for ent in chosen_entries])
            join_day = max(ent[2][1] for ent in chosen_entries)
            people = [ent[2][0] for ent in chosen_entries]
            wait_acts = []
            for ent in chosen_entries:
                la = ent[2][3]
                if la is not None and la not in a["preds"] and la not in wait_acts:
                    wait_acts.append(la)
        else:
            start = rd
            join_day = 1
            people = ["-"]
            wait_acts = []

        eff_dur = round(a["dur"] * dur_mult, 4)
        end = start + eff_dur - 1
        fin[a["id"]] = end
        plan[a["id"]] = {
            "people": people,
            "people_str": ", ".join(people),
            "wait_acts": wait_acts,
            "join_day": join_day,
            "dur_mult": dur_mult,
            "eff_dur": eff_dur,
            "start": start,
            "end": end,
        }
        for role, i, _ in chosen_entries:
            slots[role][i][2] = end
            slots[role][i][3] = a["id"]
        remaining.remove(a)

    return max(fin.values()), plan, active_people


def inject_cached_values(xlsx_path: Path, cache_map: dict[str, dict[str, tuple[str | None, str]]]):
    """Isi fullCalcOnLoad='1' dan <v> cache tanpa mengubah formula <f>."""
    ET.register_namespace("", "http://schemas.openxmlformats.org/spreadsheetml/2006/main")
    ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
    NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"

    tmp_path = xlsx_path.with_suffix(".tmp.xlsx")
    with zipfile.ZipFile(xlsx_path, "r") as zin:
        wb_xml = ET.fromstring(zin.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}
        target_to_name = {}
        for sh in wb_xml.findall(f".//{NS_MAIN}sheet"):
            name = sh.attrib["name"]
            rid = sh.attrib[f"{NS_REL}id"]
            tgt = rid_to_target[rid].lstrip("/")
            if not tgt.startswith("xl/"):
                tgt = "xl/" + tgt
            target_to_name[tgt] = name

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
                    scache = cache_map[target_to_name[item.filename]]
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


def evaluate_subproject(activities, risks, scenarios, plans, rng_data):
    """Evaluasi eksak Python atas formula seluruh skenario pada 1 subproyek."""
    act_idx = {a["id"]: i for i, a in enumerate(activities)}
    risks_by_target: dict[str, list[tuple[int, dict]]] = {}
    for rk_i, rk in enumerate(risks):
        risks_by_target.setdefault(rk["target"], []).append((rk_i, rk))

    t_plan = max(plans["S0"][a["id"]]["end"] for a in activities)
    results = {}

    for sc in scenarios:
        code = sc["code"]
        plan = plans[code]
        t_det = max(plan[a["id"]]["end"] for a in activities)
        cr_min, cr_max = sc["cr_min"], sc["cr_max"]
        f_min, f_max = sc["f_min"], sc["f_max"]

        rows = []
        for it in range(N_ITER):
            p_cr_eff = round(cr_min + rng_data["u_pcr"][it] * (cr_max - cr_min), 4)
            f_mit_eff = round(f_min + rng_data["u_fmit"][it] * (f_max - f_min), 4)

            durs = []
            n_cr = 0
            for j, a in enumerate(activities):
                u_cr = rng_data["u_cr"][it][j]
                u_cls = rng_data["u_cls"][it][j]
                u_mag = rng_data["u_mag"][it][j]
                if u_cr < p_cr_eff:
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
                for rk_i, rk in risks_by_target.get(a["id"], []):
                    if rng_data["u_risk"][it][rk_i] < rk["prob"]:
                        scale = IMPACT_SCALE[rk["level"]][0]
                        r_add += a["dur"] * scale * f_mit_eff

                eff_base = plan[a["id"]]["eff_dur"]
                durs.append(round(eff_base * (1.0 + add_pct) + r_add, 4))

            n_risk = sum(
                1 for rk_i, rk in enumerate(risks) if rng_data["u_risk"][it][rk_i] < rk["prob"]
            )

            fins = [0.0] * len(activities)
            done = set()
            while len(done) < len(activities):
                progressed = False
                for j, a in enumerate(activities):
                    if j in done:
                        continue
                    info = plan[a["id"]]
                    deps = list(a["preds"]) + [w for w in info["wait_acts"] if w not in a["preds"]]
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
                    raise RuntimeError(f"Siklus terdeteksi di {code}")

            selesai = max(fins)
            delay = selesai - t_plan
            gt5 = 1 if delay > 0.05 * t_plan else 0
            gt10 = 1 if delay > 0.10 * t_plan else 0
            status = "Terlambat" if gt5 == 1 else "Tepat Waktu"
            rows.append(
                {
                    "iter": it + 1,
                    "selesai": selesai,
                    "delay": delay,
                    "status": status,
                    "gt5": gt5,
                    "gt10": gt10,
                    "p_cr_eff": p_cr_eff,
                    "f_mit_eff": f_mit_eff,
                    "n_cr": n_cr,
                    "n_risk": n_risk,
                    "durs": durs,
                    "fins": fins,
                }
            )

        s_vals = [r["selesai"] for r in rows]
        d_vals = [r["delay"] for r in rows]
        c_late5 = sum(r["gt5"] for r in rows)
        c_late10 = sum(r["gt10"] for r in rows)
        c_ontime = N_ITER - c_late5
        p_late5 = c_late5 / N_ITER
        p_late10 = c_late10 / N_ITER
        p_ontime = c_ontime / N_ITER
        results[code] = {
            "t_det": t_det,
            "rows": rows,
            "cnt_ontime": c_ontime,
            "cnt_late5": c_late5,
            "cnt_late10": c_late10,
            "p_ontime": p_ontime,
            "p_late5": p_late5,
            "p_late10": p_late10,
            "se_p5": math.sqrt(p_late5 * (1.0 - p_late5) / N_ITER),
            "avg_selesai": statistics.mean(s_vals),
            "med_selesai": statistics.median(s_vals),
            "avg_delay": statistics.mean(d_vals),
            "med_delay": statistics.median(d_vals),
            "min_selesai": min(s_vals),
            "max_selesai": max(s_vals),
            "avg_pcr": statistics.mean(r["p_cr_eff"] for r in rows),
            "avg_fmit": statistics.mean(r["f_mit_eff"] for r in rows),
        }
    return t_plan, results


def build_subproject_workbook(idx: int):
    meta = SUBPROJECT_META[idx]
    code_sp = meta["code"]
    scenarios = meta["scenarios"]
    extra_refs = meta["extra_refs"]
    bin_w = meta["bin_width"]

    activities, resources, risks = load_subproject(idx)
    n_act = len(activities)
    n_rk = len(risks)
    act_idx = {a["id"]: i for i, a in enumerate(activities)}
    risks_by_target: dict[str, list[tuple[int, dict]]] = {}
    for rk_i, rk in enumerate(risks):
        risks_by_target.setdefault(rk["target"], []).append((rk_i, rk))

    plans = {}
    t_dets = {}
    for sc in scenarios:
        t_det, plan, _ = compute_fcfs_multi(activities, resources, sc["cap"])
        plans[sc["code"]] = plan
        t_dets[sc["code"]] = t_det

    rng = random.Random(meta["seed"])
    rng_data = {
        "u_pcr": [round(rng.random(), 8) for _ in range(N_ITER)],
        "u_fmit": [round(rng.random(), 8) for _ in range(N_ITER)],
        "u_cr": [[round(rng.random(), 8) for _ in range(n_act)] for _ in range(N_ITER)],
        "u_cls": [[round(rng.random(), 8) for _ in range(n_act)] for _ in range(N_ITER)],
        "u_mag": [[round(rng.random(), 8) for _ in range(n_act)] for _ in range(N_ITER)],
        "u_risk": [[round(rng.random(), 8) for _ in range(n_rk)] for _ in range(N_ITER)],
    }

    t_plan, sim_results = evaluate_subproject(activities, risks, scenarios, plans, rng_data)

    # Tentukan rentang histogram seragam (Bagian A/B22 & Bagian D/M27 memakai bin_w & grid identik)
    s0_vals = [r["selesai"] for r in sim_results["S0"]["rows"]]
    global_min = min(sim_results[sc["code"]]["min_selesai"] for sc in scenarios)
    global_max = max(sim_results[sc["code"]]["max_selesai"] for sc in scenarios)
    while int(t_plan) + 6 * bin_w <= max(s0_vals):
        bin_w += 1
    start_edge = int(t_plan) - max(0, int(math.ceil((t_plan - global_min) / bin_w)) * bin_w)
    end_edge = start_edge + int(math.ceil((global_max - start_edge + 0.01) / bin_w)) * bin_w
    bins_d = [(f"{b}–{b + bin_w}", float(b), float(b + bin_w)) for b in range(start_edge, end_edge, bin_w)]
    if not bins_d:
        bins_d = [(f"{int(t_plan)}–{int(t_plan)+bin_w}", float(int(t_plan)), float(int(t_plan)+bin_w))]

    # Histogram ringkas khusus Baseline S0 (6 kelas, lebar kelas & anchor identik dengan bins_d)
    s0_start = int(t_plan) - max(0, int(math.ceil((t_plan - min(s0_vals)) / bin_w)) * bin_w)
    s0_bw = bin_w
    hist_s0 = []
    for k in range(6):
        lo = float(s0_start + k * bin_w)
        hi = float(lo + bin_w)
        cnt = sum(1 for v in s0_vals if lo <= v < hi) if k < 5 else sum(1 for v in s0_vals if v >= lo)
        lbl = f"{int(lo)}–{int(hi)}" if k < 5 else f"≥ {int(lo)}"
        hist_s0.append((lbl, lo, hi, cnt, cnt / N_ITER))

    # Hitung modus tiap skenario berdasarkan bins_d
    mode_strs = {}
    for sc in scenarios:
        vals = [r["selesai"] for r in sim_results[sc["code"]]["rows"]]
        counts = [
            sum(1 for v in vals if lo <= v < hi) if bi < len(bins_d) - 1 else sum(1 for v in vals if v >= lo)
            for bi, (_, lo, hi) in enumerate(bins_d)
        ]
        max_c = max(counts)
        top_bi = counts.index(max_c)
        mode_strs[sc["code"]] = f"{bins_d[top_bi][0]} hari ({round(max_c * 100 / N_ITER)}%)"

    wb = openpyxl.Workbook()
    cache_map: dict[str, dict[str, tuple[str | None, str]]] = {}

    def rcache(sn: str, coord: str, val):
        if isinstance(val, str):
            cache_map.setdefault(sn, {})[coord] = ("str", val)
        elif isinstance(val, bool):
            cache_map.setdefault(sn, {})[coord] = (None, "1" if val else "0")
        elif isinstance(val, int):
            cache_map.setdefault(sn, {})[coord] = (None, str(val))
        else:
            cache_map.setdefault(sn, {})[coord] = (None, repr(float(val)))

    # Sheet 1: README
    ws_rm = wb.active
    ws_rm.title = "README"
    ws_rm["A1"] = f"PRE-02 — Simulasi {code_sp}: {meta['title']}"
    ws_rm["A1"].font = F_TITLE
    ws_rm.merge_cells("A1:D1")
    ws_rm.row_dimensions[1].height = 26
    ws_rm["A2"] = (
        f"Sumber: {meta['pmp']} (MP_sumber_data) — {n_act} aktivitas, {len(resources)} personel/tim, "
        f"{n_rk} risiko, Baseline T = {t_plan:.0f} hari kerja, 100 iterasi per skenario."
    )
    ws_rm["A2"].font = F_SUB
    ws_rm.merge_cells("A2:D2")

    rm_items = [
        ("Alur Membaca", "Buka langsung sheet Hasil_dan_Perbandingan untuk melihat laporan Baseline (S0), perbandingan seluruh skenario variasi X → Y, 2 grafik batang, dan 6 cek validasi LULUS/GAGAL."),
        ("Variasi Sumber Daya", "Skenario resource diuji bertingkat (1, 2, 3 orang / tim) sesuai arahan Pak Yaqin agar kurva perubahan antrean dan probabilitas keterlambatan terlihat jelas."),
        ("Rentang Acak CR & Risiko", "Peluang CR dan faktor mitigasi risiko f disimulasikan dengan rentang acak per iterasi: CR Rendah (0%–5%), CR Tinggi (20%–25%), Mitigasi Kuat (0,10–0,20), Minim Mitigasi (0,80–1,00)."),
        ("Ambang Keterlambatan", f"Batas utama (PMP-01 Change Control): > 5% T ({t_plan * 1.05:.2f} hari). Batas eskalasi Sponsor: > 10% T ({t_plan * 1.10:.2f} hari)."),
        ("Demo Acak Ulang (RAND)", "Ubah sel kuning Parameter_Skenario!C6 dari 1 (Beku) ke 0 (RAND hidup), lalu klik tab Formula → Hitung Buku Kerja di ONLYOFFICE (atau Fn+F9 / hapus 1 sel kosong)."),
        ("Rekap Lintas Subproyek", "Perbandingan seluruh 8 subproyek (P-FNE-01 s.d. P-FNE-08) ada di file PRE-02_Rekap_8_Subproyek.xlsx."),
    ]
    ws_rm.cell(row=4, column=1, value="Topik")
    ws_rm.cell(row=4, column=2, value="Penjelasan")
    ws_rm.merge_cells("B4:D4")
    style_row(ws_rm, 4, 1, 4, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_LEFT)
    for k, (tp, ds) in enumerate(rm_items):
        r = 5 + k
        ws_rm.cell(row=r, column=1, value=tp)
        ws_rm.cell(row=r, column=2, value=ds)
        ws_rm.merge_cells(f"B{r}:D{r}")
        style_row(ws_rm, r, 1, 4, font=F_BODY, border=BORDER_CELL, align=AL_LEFT)
        ws_rm.cell(row=r, column=1).font = F_BOLD
        ws_rm.row_dimensions[r].height = 28

    ws_rm.column_dimensions["A"].width = 24
    ws_rm.column_dimensions["B"].width = 30
    ws_rm.column_dimensions["C"].width = 30
    ws_rm.column_dimensions["D"].width = 48

    # Pre-create ordered sheets
    ws_res = wb.create_sheet("Hasil_dan_Perbandingan")
    ws_par = wb.create_sheet("Parameter_Skenario")
    ws_jad = wb.create_sheet("Jadwal_dan_Resource")
    ws_ris = wb.create_sheet("Risiko")
    ws_rnd = wb.create_sheet("Bilangan_Acak")
    sim_ws = {sc["code"]: wb.create_sheet(sc["sheet"]) for sc in scenarios}

    # =========================================================================
    # Sheet 3: Parameter_Skenario
    # =========================================================================
    ws_par["A1"] = f"Parameter Umum & Matriks Skenario — {code_sp} ({meta['title']})"
    ws_par["A1"].font = F_TITLE
    ws_par.merge_cells("A1:I1")
    ws_par["A2"] = "Sel kuning muda dapat diubah. Peluang CR & Faktor Mitigasi f menggunakan rentang [Min, Maks] yang diacak di setiap iterasi."
    ws_par["A2"].font = F_SUB
    ws_par.merge_cells("A2:I2")

    ws_par["A3"] = "1. Pengaturan Umum"
    ws_par.merge_cells("A3:I3")
    style_row(ws_par, 3, 1, 9, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    for r, kd, lbl, val, nf, note in [
        (4, "BATAS_5", "Batas terlambat utama (fraksi T)", 0.05, "0.0%", "PMP-01 Change Control: perubahan > 5% baseline perlu persetujuan Sponsor."),
        (5, "BATAS_10", "Batas eskalasi (fraksi T)", 0.10, "0.0%", "PMP-01: schedule delay > 10% baseline dieskalasi ke Sponsor."),
        (6, "MODE_ACAK", "Saklar bilangan acak (1=Beku, 0=RAND hidup)", 1, "0", "1 = hasil tetap & reproducible; 0 = acak ulang semua skenario serentak."),
    ]:
        ws_par.cell(row=r, column=1, value=kd)
        ws_par.cell(row=r, column=2, value=lbl)
        cv = ws_par.cell(row=r, column=3, value=val)
        cv.number_format = nf
        ws_par.cell(row=r, column=4, value=note)
        ws_par.merge_cells(f"D{r}:I{r}")
        style_row(ws_par, r, 1, 9, font=F_BODY, border=BORDER_CELL, align=AL_LEFT)
        cv.fill = FILL_INPUT
        cv.font = F_BOLD
        cv.alignment = AL_CENTER
        ws_par.cell(row=r, column=1).alignment = AL_CENTER

    ws_par["A8"] = "2. Kelas Kesulitan Change Request (CR)"
    ws_par.merge_cells("A8:I8")
    style_row(ws_par, 8, 1, 9, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    for ci, h in enumerate(["Kelas", "Peluang Kelas", "Tambahan Min", "Tambahan Maks", "Kumulatif", "Keterangan"], 1):
        ws_par.cell(row=9, column=ci, value=h)
    ws_par.merge_cells("F9:I9")
    style_row(ws_par, 9, 1, 9, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    cum = 0.0
    for k, (kls, prob, lo, hi) in enumerate(CR_CLASSES):
        r = 10 + k
        cum += prob
        ws_par.cell(row=r, column=1, value=kls)
        ws_par.cell(row=r, column=2, value=prob).number_format = "0.0%"
        ws_par.cell(row=r, column=3, value=lo).number_format = "0.0%"
        ws_par.cell(row=r, column=4, value=hi).number_format = "0.0%"
        ws_par.cell(row=r, column=5, value=f"=SUM($B$10:B{r})").number_format = "0.0%"
        rcache("Parameter_Skenario", f"E{r}", cum)
        ws_par.cell(row=r, column=6, value="Arahan dosen bimbingan 7 Okt 2026; peluang kelas = asumsi.")
        ws_par.merge_cells(f"F{r}:I{r}")
        style_row(ws_par, r, 1, 9, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        for ci in (2, 3, 4):
            ws_par.cell(row=r, column=ci).fill = FILL_INPUT
        ws_par.cell(row=r, column=6).alignment = AL_LEFT

    ws_par["A14"] = "3. Skala Dampak Jadwal Risiko (PMP-01 §9.3.1 Probability-Impact Matrix)"
    ws_par.merge_cells("A14:I14")
    style_row(ws_par, 14, 1, 9, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    for ci, h in enumerate(["Kode", "Level", "Skala Dampak", "Deskripsi", "Dampak Efektif (S0)", "Catatan"], 1):
        ws_par.cell(row=15, column=ci, value=h)
    ws_par.merge_cells("F15:I15")
    style_row(ws_par, 15, 1, 9, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    for lvl in range(1, 6):
        r = 15 + lvl
        sv, sd = IMPACT_SCALE[lvl]
        ws_par.cell(row=r, column=1, value=f"LVL-{lvl}")
        ws_par.cell(row=r, column=2, value=lvl)
        ws_par.cell(row=r, column=3, value=sv).number_format = "0.0%"
        ws_par.cell(row=r, column=4, value=sd)
        ws_par.cell(row=r, column=5, value=f"=C{r}*AVERAGE($F$24:$G$24)").number_format = "0.0%"
        rcache("Parameter_Skenario", f"E{r}", sv * 0.40)
        ws_par.cell(row=r, column=6, value="Nilai tengah rentang; >20% dipakai 25%.")
        ws_par.merge_cells(f"F{r}:I{r}")
        style_row(ws_par, r, 1, 9, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_par.cell(row=r, column=3).fill = FILL_INPUT
        ws_par.cell(row=r, column=6).alignment = AL_LEFT

    ws_par["A22"] = "4. Matriks Parameter Skenario (Variabel Bebas X: Resource, Rentang CR, Rentang Mitigasi f)"
    ws_par.merge_cells("A22:I22")
    style_row(ws_par, 22, 1, 9, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    for ci, h in enumerate(["Kode", "Nama Skenario", "Variabel Bebas (X)", "CR Min", "CR Maks", "f Min", "f Maks", "Resource", "Determ. (hari)"], 1):
        ws_par.cell(row=23, column=ci, value=h)
    style_row(ws_par, 23, 1, 9, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)

    for i, sc in enumerate(scenarios):
        r = 24 + i
        ws_par.cell(row=r, column=1, value=sc["code"])
        ws_par.cell(row=r, column=2, value=sc["name"])
        ws_par.cell(row=r, column=3, value=sc["x_desc"])
        ws_par.cell(row=r, column=4, value=sc["cr_min"]).number_format = "0.0%"
        ws_par.cell(row=r, column=5, value=sc["cr_max"]).number_format = "0.0%"
        ws_par.cell(row=r, column=6, value=sc["f_min"]).number_format = "0.00"
        ws_par.cell(row=r, column=7, value=sc["f_max"]).number_format = "0.00"
        ws_par.cell(row=r, column=8, value=sc["cap_lbl"])
        det_col_l = get_column_letter(7 + i * 2)  # Selesai determ di Jadwal_dan_Resource
        ws_par.cell(row=r, column=9, value=f"=Jadwal_dan_Resource!${det_col_l}${5 + n_act}").number_format = "0.0"
        rcache("Parameter_Skenario", f"I{r}", t_dets[sc["code"]])
        style_row(ws_par, r, 1, 9, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_par.cell(row=r, column=1).font = F_BOLD
        ws_par.cell(row=r, column=2).alignment = AL_LEFT
        ws_par.cell(row=r, column=3).alignment = AL_LEFT
        for ci in (4, 5, 6, 7):
            ws_par.cell(row=r, column=ci).fill = FILL_INPUT

    for col, w in [("A", 14), ("B", 28), ("C", 40), ("D", 10), ("E", 10), ("F", 10), ("G", 10), ("H", 18), ("I", 13)]:
        ws_par.column_dimensions[col].width = w
    ws_par.freeze_panes = "A4"

    # =========================================================================
    # Sheet 4: Jadwal_dan_Resource
    # =========================================================================
    ws_jad["A1"] = f"Jadwal Aktivitas & Sumber Daya — {code_sp} ({meta['pmp']})"
    ws_jad["A1"].font = F_TITLE
    max_j_col = 5 + len(scenarios) * 2
    ws_jad.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_j_col)
    ws_jad["A2"] = f"Baseline T = {t_plan:.0f} hari kerja | Durasi efektif pada skenario resource kurang dari kebutuhan otomatis dikalikan (kebutuhan/tersedia)."
    ws_jad["A2"].font = F_SUB
    ws_jad.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_j_col)

    base_j_hdr = ["ID", "Aktivitas", "Durasi (hari)", "Predecessor", "Kebutuhan Resource"]
    for ci, h in enumerate(base_j_hdr, 1):
        ws_jad.cell(row=3, column=ci, value=h)
    for si, sc in enumerate(scenarios):
        ws_jad.cell(row=3, column=6 + si * 2, value=f"Petugas ({sc['code']})")
        ws_jad.cell(row=3, column=7 + si * 2, value=f"Selesai {sc['code']}")
    style_row(ws_jad, 3, 1, max_j_col, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_jad.row_dimensions[3].height = 24

    for j, a in enumerate(activities):
        r = 4 + j
        ws_jad.cell(row=r, column=1, value=a["id"])
        ws_jad.cell(row=r, column=2, value=a["name"])
        ws_jad.cell(row=r, column=3, value=a["dur"]).number_format = "0.0"
        ws_jad.cell(row=r, column=4, value=a["pred_str"])
        ws_jad.cell(row=r, column=5, value=a["req_str"])
        for si, sc in enumerate(scenarios):
            info = plans[sc["code"]][a["id"]]
            w_txt = f" (tunggu {','.join(info['wait_acts'])})" if info["wait_acts"] else ""
            m_txt = f" [x{info['dur_mult']:.1f}]" if info["dur_mult"] > 1.001 else ""
            ws_jad.cell(row=r, column=6 + si * 2, value=info["people_str"] + w_txt + m_txt)
            # Note: col index 7 + si*2 (wait: Parameter_Skenario pointed to 6+si*2! Fix below!)
            fin_col_l = get_column_letter(7 + si * 2)
            deps = list(a["preds"]) + [w for w in info["wait_acts"] if w not in a["preds"]]
            refs = [f"{fin_col_l}{4 + act_idx[d]}" for d in deps]
            eff_d = info["eff_dur"]
            d_expr = f"C{r}" if abs(info["dur_mult"] - 1.0) < 1e-6 else f"C{r}*{info['dur_mult']:.4f}"
            if not refs and info["join_day"] <= 1:
                f_det = f"={d_expr}"
            else:
                args = list(refs) + ([str(info["join_day"] - 1)] if info["join_day"] > 1 else [])
                f_det = f"=MAX({','.join(args)})+{d_expr}"
            ws_jad.cell(row=r, column=7 + si * 2, value=f_det).number_format = "0.0"
            rcache("Jadwal_dan_Resource", f"{fin_col_l}{r}", info["end"])
        style_row(ws_jad, r, 1, max_j_col, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_jad.cell(row=r, column=2).alignment = AL_LEFT_NOWRAP
        ws_jad.cell(row=r, column=4).alignment = AL_LEFT_NOWRAP

    # Summary row (5 + n_act)
    sum_r = 5 + n_act
    ws_jad.cell(row=sum_r, column=2, value="TOTAL DURASI / SELESAI DETERMINISTIK (T)")
    ws_jad.cell(row=sum_r, column=3, value=f"=SUM(C4:C{3 + n_act})").number_format = "0.0"
    rcache("Jadwal_dan_Resource", f"C{sum_r}", sum(a["dur"] for a in activities))
    for si, sc in enumerate(scenarios):
        fin_col_l = get_column_letter(7 + si * 2)
        ws_jad.cell(row=sum_r, column=6 + si * 2, value=f"T {sc['code']} =")
        ws_jad.cell(row=sum_r, column=7 + si * 2, value=f"=MAX({fin_col_l}4:{fin_col_l}{3 + n_act})").number_format = "0.0"
        rcache("Jadwal_dan_Resource", f"{fin_col_l}{sum_r}", t_dets[sc["code"]])
    style_row(ws_jad, sum_r, 1, max_j_col, font=F_BOLD, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    ws_jad.cell(row=sum_r, column=2).alignment = AL_LEFT

    # Tabel B: Daftar personel PMP
    rb_hdr = sum_r + 3
    ws_jad.cell(row=rb_hdr, column=1, value=f"Tabel B — Daftar {len(resources)} Personel / Tim ({meta['pmp']})")
    ws_jad.merge_cells(start_row=rb_hdr, start_column=1, end_row=rb_hdr, end_column=5)
    style_row(ws_jad, rb_hdr, 1, 5, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    for ci, h in enumerate(["Orang / Tim", "Role (Pool)", "Mulai (hari)", "Selesai (hari)", "Sumber"], 1):
        ws_jad.cell(row=rb_hdr + 1, column=ci, value=h)
    style_row(ws_jad, rb_hdr + 1, 1, 5, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    for ri, res in enumerate(resources):
        rr = rb_hdr + 2 + ri
        ws_jad.cell(row=rr, column=1, value=res["person"])
        ws_jad.cell(row=rr, column=2, value=res["role"])
        ws_jad.cell(row=rr, column=3, value=res["start_day"]).number_format = "0"
        ws_jad.cell(row=rr, column=4, value=res["end_day"] if res["end_day"] else "s.d. selesai")
        ws_jad.cell(row=rr, column=5, value=res["source"])
        style_row(ws_jad, rr, 1, 5, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_jad.cell(row=rr, column=5).alignment = AL_LEFT_NOWRAP

    ws_jad.column_dimensions["A"].width = 11
    ws_jad.column_dimensions["B"].width = 34
    ws_jad.column_dimensions["C"].width = 12
    ws_jad.column_dimensions["D"].width = 20
    ws_jad.column_dimensions["E"].width = 20
    for si in range(len(scenarios)):
        ws_jad.column_dimensions[get_column_letter(6 + si * 2)].width = 22
        ws_jad.column_dimensions[get_column_letter(7 + si * 2)].width = 12
    ws_jad.freeze_panes = "C4"

    # =========================================================================
    # Sheet 5: Risiko
    # =========================================================================
    ws_ris["A1"] = f"Register {n_rk} Risiko — {code_sp} ({meta['pmp']})"
    ws_ris["A1"].font = F_TITLE
    ws_ris.merge_cells("A1:H1")
    ws_ris["A2"] = "Dampak Efektif (S0) = Skala Dampak × f Baseline (0,40). Tiap risiko dipetakan ke aktivitas terdampak."
    ws_ris["A2"].font = F_SUB
    ws_ris.merge_cells("A2:H2")

    for ci, h in enumerate(["ID", "Nama Risiko", "Peluang Register", "Level Dampak", "Skala Dampak", "Dampak Efektif (S0)", "Aktivitas Terdampak", "Sumber"], 1):
        ws_ris.cell(row=3, column=ci, value=h)
    style_row(ws_ris, 3, 1, 8, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)

    for k, rk in enumerate(risks):
        r = 4 + k
        sv = IMPACT_SCALE[rk["level"]][0]
        ws_ris.cell(row=r, column=1, value=rk["id"])
        ws_ris.cell(row=r, column=2, value=rk["name"])
        cp = ws_ris.cell(row=r, column=3, value=rk["prob"])
        cp.number_format = "0.0%"
        ws_ris.cell(row=r, column=4, value=rk["level"]).number_format = "0"
        ws_ris.cell(row=r, column=5, value=f"=INDEX(Parameter_Skenario!$C$16:$C$20,MATCH(D{r},Parameter_Skenario!$B$16:$B$20,0))").number_format = "0.0%"
        rcache("Risiko", f"E{r}", sv)
        ws_ris.cell(row=r, column=6, value=f"=E{r}*AVERAGE(Parameter_Skenario!$F$24:$G$24)").number_format = "0.0%"
        rcache("Risiko", f"F{r}", sv * 0.40)
        ws_ris.cell(row=r, column=7, value=rk["target"])
        ws_ris.cell(row=r, column=8, value=rk["source"])
        style_row(ws_ris, r, 1, 8, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_ris.cell(row=r, column=2).alignment = AL_LEFT_NOWRAP
        ws_ris.cell(row=r, column=8).alignment = AL_LEFT_NOWRAP
        cp.fill = FILL_INPUT

    ws_ris.cell(row=4 + n_rk + 1, column=2, value="Jumlah risiko disimulasikan")
    ws_ris.cell(row=4 + n_rk + 1, column=3, value=f"=COUNTA(A4:A{3 + n_rk})").number_format = "0"
    rcache("Risiko", f"C{4 + n_rk + 1}", n_rk)
    style_row(ws_ris, 4 + n_rk + 1, 1, 8, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)
    ws_ris.cell(row=4 + n_rk + 1, column=2).alignment = AL_LEFT
    for col, w in [("A", 13), ("B", 38), ("C", 16), ("D", 13), ("E", 14), ("F", 18), ("G", 18), ("H", 28)]:
        ws_ris.column_dimensions[col].width = w
    ws_ris.freeze_panes = "A4"

    # =========================================================================
    # Sheet 6: Bilangan_Acak (A=u_pCR, B=u_fMit, uCR, uKls, uBsr, uRisk)
    # =========================================================================
    u_cr_start = 3
    u_cls_start = u_cr_start + n_act
    u_mag_start = u_cls_start + n_act
    u_rk_start = u_mag_start + n_act
    u_cr_end_l = get_column_letter(u_cr_start + n_act - 1)
    u_rk_start_l = get_column_letter(u_rk_start)
    u_rk_end_l = get_column_letter(u_rk_start + n_rk - 1)

    ws_rnd["A1"] = f"Bilangan Acak Bersama (CRN) — {code_sp}: 100 Universe × {2 + 3 * n_act + n_rk} Undian"
    ws_rnd["A1"].font = F_TITLE
    ws_rnd.merge_cells("A1:K1")
    ws_rnd["A2"] = "Saklar: Parameter_Skenario!C6 (1=Beku, 0=RAND hidup)"
    ws_rnd.merge_cells("A2:K2")
    ws_rnd["A2"].font = F_SUB

    # Baris 2 di atas uRisk merujuk peluang tiap risiko
    for k, rk in enumerate(risks):
        ci = u_rk_start + k
        c = ws_rnd.cell(row=2, column=ci, value=f"=Risiko!C{4 + k}")
        c.number_format = "0.0%"
        rcache("Bilangan_Acak", f"{get_column_letter(ci)}2", rk["prob"])

    ws_rnd.cell(row=3, column=1, value="u_pCR").fill = FILL_HDR_ALT
    ws_rnd.cell(row=3, column=2, value="u_fMit").fill = FILL_HDR_ALT
    ws_rnd.cell(row=3, column=1).font = F_HDR
    ws_rnd.cell(row=3, column=2).font = F_HDR
    for j, a in enumerate(activities):
        ws_rnd.cell(row=3, column=u_cr_start + j, value=f"uCR_{a['id']}").font = F_HDR
        ws_rnd.cell(row=3, column=u_cls_start + j, value=f"uKls_{a['id']}").font = F_HDR
        ws_rnd.cell(row=3, column=u_mag_start + j, value=f"uBsr_{a['id']}").font = F_HDR
    for k, rk in enumerate(risks):
        c = ws_rnd.cell(row=3, column=u_rk_start + k, value=f"uRk_{rk['id']}")
        c.font = F_HDR
        c.fill = FILL_HDR_WARN

    for it in range(N_ITER):
        r = 4 + it
        vp = rng_data["u_pcr"][it]
        vf = rng_data["u_fmit"][it]
        ws_rnd.cell(row=r, column=1, value=f"=IF(Parameter_Skenario!$C$6=1,{vp:.8f},RAND())")
        rcache("Bilangan_Acak", f"A{r}", vp)
        ws_rnd.cell(row=r, column=2, value=f"=IF(Parameter_Skenario!$C$6=1,{vf:.8f},RAND())")
        rcache("Bilangan_Acak", f"B{r}", vf)
        for j in range(n_act):
            for base_c, key in ((u_cr_start, "u_cr"), (u_cls_start, "u_cls"), (u_mag_start, "u_mag")):
                v = rng_data[key][it][j]
                col_c = base_c + j
                ws_rnd.cell(row=r, column=col_c, value=f"=IF(Parameter_Skenario!$C$6=1,{v:.8f},RAND())")
                rcache("Bilangan_Acak", f"{get_column_letter(col_c)}{r}", v)
        for k in range(n_rk):
            v = rng_data["u_risk"][it][k]
            col_c = u_rk_start + k
            ws_rnd.cell(row=r, column=col_c, value=f"=IF(Parameter_Skenario!$C$6=1,{v:.8f},RAND())")
            rcache("Bilangan_Acak", f"{get_column_letter(col_c)}{r}", v)

    ws_rnd.freeze_panes = "C4"

    # =========================================================================
    # Sheets 7..: Sheet Simulasi per Skenario
    # =========================================================================
    dur_start = 11  # K
    fin_start = dur_start + n_act
    fin_start_l = get_column_letter(fin_start)
    fin_end_l = get_column_letter(fin_start + n_act - 1)
    t_plan_ref = f"Jadwal_dan_Resource!$G${sum_r}"

    for si, sc in enumerate(scenarios):
        code = sc["code"]
        sn = sc["sheet"]
        ws = sim_ws[code]
        pr = 24 + si
        plan = plans[code]
        rows_data = sim_results[code]["rows"]

        ws["A1"] = f"{code_sp} | {code}: {sc['name']} — 100 Iterasi"
        ws["A1"].font = F_TITLE
        ws.merge_cells("A1:J1")
        ws["A2"] = f"X: {sc['x_desc']} | Baseline T = {t_plan:.0f} hari | Ambang >5% T = {t_plan * 1.05:.2f} hari"
        ws["A2"].font = F_SUB
        ws.merge_cells("A2:J2")

        left_hdr = ["Iterasi", "Selesai (hari)", "Telat vs T", "Status (>5% T)", "Telat >5% T", "Telat >10% T", "p_CR Efektif", "f_Mit Efektif", "Jml CR", "Jml Risiko"]
        for ci, h in enumerate(left_hdr, 1):
            ws.cell(row=3, column=ci, value=h)
        style_row(ws, 3, 1, 10, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
        for j, a in enumerate(activities):
            cd = ws.cell(row=3, column=dur_start + j, value=f"Dur_{a['id']}")
            cd.font = F_HDR
            cd.fill = FILL_HDR
            cd.alignment = AL_CENTER
            cf = ws.cell(row=3, column=fin_start + j, value=f"Fin_{a['id']}")
            cf.font = F_HDR
            cf.fill = FILL_SOFT
            cf.alignment = AL_CENTER

        for it in range(N_ITER):
            r = 4 + it
            rd = rows_data[it]
            ws.cell(row=r, column=1, value=it + 1).number_format = "0"
            ws.cell(row=r, column=2, value=f"=MAX({fin_start_l}{r}:{fin_end_l}{r})").number_format = "0.00"
            ws.cell(row=r, column=3, value=f"=B{r}-{t_plan_ref}").number_format = "0.00"
            cst = ws.cell(row=r, column=4, value=f'=IF(C{r}>Parameter_Skenario!$C$4*{t_plan_ref},"Terlambat","Tepat Waktu")')
            ws.cell(row=r, column=5, value=f"=IF(C{r}>Parameter_Skenario!$C$4*{t_plan_ref},1,0)").number_format = "0"
            ws.cell(row=r, column=6, value=f"=IF(C{r}>Parameter_Skenario!$C$5*{t_plan_ref},1,0)").number_format = "0"
            ws.cell(row=r, column=7, value=f"=ROUND(Parameter_Skenario!$D${pr}+Bilangan_Acak!A{r}*(Parameter_Skenario!$E${pr}-Parameter_Skenario!$D${pr}),4)").number_format = "0.0%"
            ws.cell(row=r, column=8, value=f"=ROUND(Parameter_Skenario!$F${pr}+Bilangan_Acak!B{r}*(Parameter_Skenario!$G${pr}-Parameter_Skenario!$F${pr}),4)").number_format = "0.00"
            ws.cell(row=r, column=9, value=f'=COUNTIF(Bilangan_Acak!C{r}:{u_cr_end_l}{r},"<"&G{r})').number_format = "0"
            ws.cell(row=r, column=10, value=f"=SUMPRODUCT((Bilangan_Acak!{u_rk_start_l}{r}:{u_rk_end_l}{r}<Bilangan_Acak!${u_rk_start_l}$2:${u_rk_end_l}$2)*1)").number_format = "0"

            rcache(sn, f"B{r}", rd["selesai"])
            rcache(sn, f"C{r}", rd["delay"])
            rcache(sn, f"D{r}", rd["status"])
            rcache(sn, f"E{r}", rd["gt5"])
            rcache(sn, f"F{r}", rd["gt10"])
            rcache(sn, f"G{r}", rd["p_cr_eff"])
            rcache(sn, f"H{r}", rd["f_mit_eff"])
            rcache(sn, f"I{r}", rd["n_cr"])
            rcache(sn, f"J{r}", rd["n_risk"])

            if rd["gt5"] == 1:
                cst.fill = FILL_BAD
                cst.font = F_BAD
            else:
                cst.fill = FILL_OK
                cst.font = F_OK

            # Durasi final (minimal formatting to keep file size super light for P02!)
            for j, a in enumerate(activities):
                u_cr_l = get_column_letter(u_cr_start + j)
                u_cls_l = get_column_letter(u_cls_start + j)
                u_mag_l = get_column_letter(u_mag_start + j)
                dur_ref = f"Jadwal_dan_Resource!$C${4 + j}"
                mult = plan[a["id"]]["dur_mult"]
                base_expr = dur_ref if abs(mult - 1.0) < 1e-6 else f"({dur_ref}*{mult:.4f})"
                cr_expr = (
                    f"IF(Bilangan_Acak!{u_cr_l}{r}<$G{r},"
                    f"IF(Bilangan_Acak!{u_cls_l}{r}<Parameter_Skenario!$E$10,"
                    f"Parameter_Skenario!$C$10+Bilangan_Acak!{u_mag_l}{r}*(Parameter_Skenario!$D$10-Parameter_Skenario!$C$10),"
                    f"IF(Bilangan_Acak!{u_cls_l}{r}<Parameter_Skenario!$E$11,"
                    f"Parameter_Skenario!$C$11,Parameter_Skenario!$C$12)),0)"
                )
                r_expr = ""
                for rk_i, _ in risks_by_target.get(a["id"], []):
                    u_rk_l = get_column_letter(u_rk_start + rk_i)
                    rk_r = 4 + rk_i
                    r_expr += f"+IF(Bilangan_Acak!{u_rk_l}{r}<Risiko!$C${rk_r},{dur_ref}*Risiko!$E${rk_r}*$H{r},0)"
                cd_i = dur_start + j
                ws.cell(row=r, column=cd_i, value=f"=ROUND({base_expr}*(1+{cr_expr}){r_expr},4)")
                rcache(sn, f"{get_column_letter(cd_i)}{r}", rd["durs"][j])

            for j, a in enumerate(activities):
                info = plan[a["id"]]
                deps = list(a["preds"]) + [w for w in info["wait_acts"] if w not in a["preds"]]
                refs = [f"{get_column_letter(fin_start + act_idx[d])}{r}" for d in deps]
                dc = f"{get_column_letter(dur_start + j)}{r}"
                if not refs and info["join_day"] <= 1:
                    ff = f"={dc}"
                else:
                    args = list(refs) + ([str(info["join_day"] - 1)] if info["join_day"] > 1 else [])
                    ff = f"=MAX({','.join(args)})+{dc}"
                cf_i = fin_start + j
                ws.cell(row=r, column=cf_i, value=ff)
                rcache(sn, f"{get_column_letter(cf_i)}{r}", rd["fins"][j])

        for ci, w in enumerate([8, 13, 12, 14, 11, 12, 12, 12, 9, 10], 1):
            ws.column_dimensions[get_column_letter(ci)].width = w
        ws.freeze_panes = "K4"

    # =========================================================================
    # Sheet 2: Hasil_dan_Perbandingan
    # =========================================================================
    ws_res["A1"] = f"Hasil Baseline & Perbandingan Skenario — {code_sp}: {meta['title']}"
    ws_res["A1"].font = F_TITLE
    ws_res.merge_cells("A1:M1")
    ws_res.row_dimensions[1].height = 26
    ws_res["A2"] = f"Sumber: {meta['pmp']} | 100 iterasi (100 universe) per skenario | Patokan T = {t_plan:.0f} hari | Semua angka 100% rumus hidup."
    ws_res["A2"].font = F_SUB
    ws_res.merge_cells("A2:M2")

    s0 = sim_results["S0"]
    ws_res["A4"] = "A. Laporan Lengkap Simulasi Baseline (S0 — Kondisi Normal, 100 Iterasi)"
    ws_res.merge_cells("A4:E4")
    style_row(ws_res, 4, 1, 5, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    ws_res.cell(row=5, column=1, value="Metrik Baseline (S0)")
    ws_res.cell(row=5, column=2, value="Nilai")
    ws_res.cell(row=5, column=3, value="Satuan")
    ws_res.merge_cells("C5:E5")
    style_row(ws_res, 5, 1, 5, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_res.cell(row=5, column=1).alignment = AL_LEFT

    s0_top_hist = max(hist_s0, key=lambda x: x[3])
    assert f"{s0_top_hist[0]} hari ({s0_top_hist[3]}%)" == mode_strs["S0"], (
        f"Modus B22 mismatch di {code_sp}: {s0_top_hist[0]} hari ({s0_top_hist[3]}%) vs {mode_strs['S0']}"
    )
    base_metrics = [
        ("Patokan Jadwal Rencana (T)", f"={t_plan_ref}", "0.00", "hari", t_plan),
        ("Batas Toleransi Tepat Waktu (T + 5% T)", f"={t_plan_ref}*(1+Parameter_Skenario!$C$4)", "0.00", "hari", t_plan * 1.05),
        ("Batas Eskalasi (T + 10% T)", f"={t_plan_ref}*(1+Parameter_Skenario!$C$5)", "0.00", "hari", t_plan * 1.10),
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
        ("Batas Bawah (Minimum)", "=MIN(Sim_S0_Baseline!B4:B103)", "0.00", "hari", s0["min_selesai"]),
        ("Batas Atas (Maksimum)", "=MAX(Sim_S0_Baseline!B4:B103)", "0.00", "hari", s0["max_selesai"]),
        ("Rentang Paling Sering Muncul (Modus)", '=INDEX(G6:G11,MATCH(MAX(J6:J11),J6:J11,0))&" hari ("&TEXT(MAX(J6:J11)/B9,"0%")&")"', "@", f"kelas {s0_bw} hari", f"{s0_top_hist[0]} hari ({s0_top_hist[3]}%)"),
    ]
    for k, (lbl, fs, nf, unit, cval) in enumerate(base_metrics):
        r = 6 + k
        ws_res.cell(row=r, column=1, value=lbl)
        cv = ws_res.cell(row=r, column=2, value=fs)
        cv.number_format = nf
        rcache("Hasil_dan_Perbandingan", f"B{r}", cval)
        ws_res.cell(row=r, column=3, value=unit)
        ws_res.merge_cells(f"C{r}:E{r}")
        style_row(ws_res, r, 1, 5, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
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

    ws_res["G4"] = "Distribusi Frekuensi Hari Selesai Baseline (S0)"
    ws_res.merge_cells("G4:K4")
    style_row(ws_res, 4, 7, 11, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    for ci, h in enumerate(["Rentang (hari)", "Batas Bawah", "Batas Atas", "Frekuensi", "Persentase"], 7):
        ws_res.cell(row=5, column=ci, value=h)
    style_row(ws_res, 5, 7, 11, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    for k, (lbl, lo, hi, cnt, pct) in enumerate(hist_s0):
        r = 6 + k
        ws_res.cell(row=r, column=7, value=lbl)
        ws_res.cell(row=r, column=8, value=lo).number_format = "0"
        ws_res.cell(row=r, column=9, value=hi if k < 5 else 999).number_format = "0"
        fc = f'=COUNTIFS(Sim_S0_Baseline!$B$4:$B$103,">="&H{r},Sim_S0_Baseline!$B$4:$B$103,"<"&I{r})' if k < 5 else f'=COUNTIFS(Sim_S0_Baseline!$B$4:$B$103,">="&H{r})'
        ws_res.cell(row=r, column=10, value=fc).number_format = "0"
        ws_res.cell(row=r, column=11, value=f"=J{r}/$B$9").number_format = "0.0%"
        rcache("Hasil_dan_Perbandingan", f"J{r}", cnt)
        rcache("Hasil_dan_Perbandingan", f"K{r}", pct)
        style_row(ws_res, r, 7, 11, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
    ws_res.cell(row=12, column=7, value="Total")
    ws_res.cell(row=12, column=10, value="=SUM(J6:J11)").number_format = "0"
    ws_res.cell(row=12, column=11, value="=SUM(K6:K11)").number_format = "0.0%"
    rcache("Hasil_dan_Perbandingan", "J12", N_ITER)
    rcache("Hasil_dan_Perbandingan", "K12", 1.0)
    style_row(ws_res, 12, 7, 11, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)

    ch1 = BarChart()
    ch1.type = "col"
    ch1.title = f"Distribusi Hari Selesai Baseline ({code_sp})"
    ch1.y_axis.title = "Frekuensi"
    ch1.legend = None
    ch1.add_data(Reference(ws_res, min_col=10, min_row=5, max_row=11), titles_from_data=True)
    ch1.set_categories(Reference(ws_res, min_col=7, min_row=6, max_row=11))
    ch1.series[0].graphicalProperties.solidFill = "4472C4"
    ch1.width = 16.5
    ch1.height = 6.2
    ws_res.add_chart(ch1, "G13")

    # Bagian B: Tabel Perbandingan Semua Skenario (+ baris rujukan bila ada)
    display_rows = []
    for si, sc in enumerate(scenarios):
        display_rows.append(("sim", si, sc["code"], sc["name"], sc["x_desc"], sc["sheet"], sc["group"]))
    for ref_code, ref_name, ref_desc, target_code, grp in extra_refs:
        tsi = next(i for i, x in enumerate(scenarios) if x["code"] == target_code)
        display_rows.append(("ref", tsi, ref_code, ref_name, ref_desc, scenarios[tsi]["sheet"], grp))

    n_disp = len(display_rows)
    b_hdr_r = 26
    b_end_r = b_hdr_r + n_disp
    ws_res["A25"] = f"B. Perbandingan Antar-Skenario ({code_sp}: Pengaruh Variabel Bebas X → Y)"
    ws_res.merge_cells("A25:M25")
    style_row(ws_res, 25, 1, 13, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    for ci, h in enumerate(["Kode", "Nama Skenario", "Variabel Bebas (X)", "Determ.", "Tepat Waktu", "Terlambat >5%T", "ΔP vs S0", "Telat >10%T", "Avg Selesai", "Avg Telat", "Min", "Maks", f"Modus ({bin_w}h)"], 1):
        ws_res.cell(row=b_hdr_r, column=ci, value=h)
    style_row(ws_res, b_hdr_r, 1, 13, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    ws_res.row_dimensions[b_hdr_r].height = 28

    d_tbl_start = b_end_r + 21  # Di bawah Bagian C + Grafik 2
    d_hdr_r = d_tbl_start + 1
    d_data_start = d_hdr_r + 1
    d_data_end = d_data_start + len(bins_d) - 1

    code_to_row = {}
    for di, (kind, si, dcode, dname, dx, sn, grp) in enumerate(display_rows):
        r = b_hdr_r + 1 + di
        code_to_row[dcode] = r
        sc_obj = scenarios[si]
        sr = sim_results[sc_obj["code"]]
        pr = 24 + si
        mcol = get_column_letter(4 + si)
        if kind == "sim":
            ws_res.cell(row=r, column=1, value=f"=Parameter_Skenario!A{pr}")
            ws_res.cell(row=r, column=2, value=f"=Parameter_Skenario!B{pr}")
            ws_res.cell(row=r, column=3, value=f"=Parameter_Skenario!C{pr}")
        else:
            ws_res.cell(row=r, column=1, value=dcode)
            ws_res.cell(row=r, column=2, value=dname)
            ws_res.cell(row=r, column=3, value=dx)
        ws_res.cell(row=r, column=4, value=f"=Parameter_Skenario!I{pr}").number_format = "0"
        ws_res.cell(row=r, column=5, value=f"=1-F{r}").number_format = "0.0%"
        ws_res.cell(row=r, column=6, value=f"=AVERAGE({sn}!E4:E103)").number_format = "0.0%"
        ws_res.cell(row=r, column=7, value=f"=F{r}-$F${b_hdr_r + 1}").number_format = "+0.0%;-0.0%;0.0%"
        ws_res.cell(row=r, column=8, value=f"=AVERAGE({sn}!F4:F103)").number_format = "0.0%"
        ws_res.cell(row=r, column=9, value=f"=AVERAGE({sn}!B4:B103)").number_format = "0.00"
        ws_res.cell(row=r, column=10, value=f"=AVERAGE({sn}!C4:C103)").number_format = "0.00"
        ws_res.cell(row=r, column=11, value=f"=MIN({sn}!B4:B103)").number_format = "0.00"
        ws_res.cell(row=r, column=12, value=f"=MAX({sn}!B4:B103)").number_format = "0.00"
        ws_res.cell(row=r, column=13, value=f'=INDEX($A${d_data_start}:$A${d_data_end},MATCH(MAX({mcol}${d_data_start}:{mcol}${d_data_end}),{mcol}${d_data_start}:{mcol}${d_data_end},0))&" hari ("&TEXT(MAX({mcol}${d_data_start}:{mcol}${d_data_end})/$B$9,"0%")&")"').number_format = "@"

        if kind == "sim":
            rcache("Hasil_dan_Perbandingan", f"A{r}", dcode)
            rcache("Hasil_dan_Perbandingan", f"B{r}", dname)
            rcache("Hasil_dan_Perbandingan", f"C{r}", dx)
        rcache("Hasil_dan_Perbandingan", f"D{r}", sr["t_det"])
        rcache("Hasil_dan_Perbandingan", f"E{r}", sr["p_ontime"])
        rcache("Hasil_dan_Perbandingan", f"F{r}", sr["p_late5"])
        rcache("Hasil_dan_Perbandingan", f"G{r}", sr["p_late5"] - s0["p_late5"])
        rcache("Hasil_dan_Perbandingan", f"H{r}", sr["p_late10"])
        rcache("Hasil_dan_Perbandingan", f"I{r}", sr["avg_selesai"])
        rcache("Hasil_dan_Perbandingan", f"J{r}", sr["avg_delay"])
        rcache("Hasil_dan_Perbandingan", f"K{r}", sr["min_selesai"])
        rcache("Hasil_dan_Perbandingan", f"L{r}", sr["max_selesai"])
        rcache("Hasil_dan_Perbandingan", f"M{r}", mode_strs[sc_obj["code"]])

        style_row(ws_res, r, 1, 13, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_res.cell(row=r, column=1).font = F_BOLD
        ws_res.cell(row=r, column=2).alignment = AL_LEFT
        ws_res.cell(row=r, column=3).alignment = AL_LEFT
        if dcode == "S0":
            ws_res.cell(row=r, column=1).fill = FILL_HDR
            ws_res.cell(row=r, column=6).fill = FILL_HDR
            ws_res.cell(row=r, column=6).font = F_BOLD
        elif kind == "ref":
            ws_res.cell(row=r, column=1).fill = FILL_SOFT
            ws_res.cell(row=r, column=6).font = F_BOLD
        elif sr["p_late5"] > s0["p_late5"] + 0.001:
            ws_res.cell(row=r, column=6).fill = FILL_BAD
            ws_res.cell(row=r, column=6).font = F_BAD
        elif sr["p_late5"] < s0["p_late5"] - 0.001:
            ws_res.cell(row=r, column=6).fill = FILL_OK
            ws_res.cell(row=r, column=6).font = F_OK
        ws_res.row_dimensions[r].height = 20

    # Bagian C: 6 Validasi Otomatis
    c_sec_r = b_end_r + 2
    ws_res.cell(row=c_sec_r, column=1, value="C. Validasi Otomatis Model (6 Pemeriksaan Portabel)")
    ws_res.merge_cells(start_row=c_sec_r, start_column=1, end_row=c_sec_r, end_column=6)
    style_row(ws_res, c_sec_r, 1, 6, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    ws_res.cell(row=c_sec_r + 1, column=1, value="No")
    ws_res.cell(row=c_sec_r + 1, column=2, value="Pemeriksaan")
    ws_res.merge_cells(start_row=c_sec_r + 1, start_column=2, end_row=c_sec_r + 1, end_column=5)
    ws_res.cell(row=c_sec_r + 1, column=6, value="Status")
    style_row(ws_res, c_sec_r + 1, 1, 6, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ws_res.cell(row=c_sec_r + 1, column=2).alignment = AL_LEFT

    r_s0 = code_to_row["S0"]
    r_crl = code_to_row["CR_Rendah"]
    r_crh = code_to_row["CR_Tinggi"]
    r_ml = code_to_row["Mit_Kuat"]
    r_mh = code_to_row["Mit_Lemah"]
    count_expr = ",".join(f"COUNT({sc['sheet']}!B4:B103)=100" for sc in scenarios)
    checks = [
        (
            f"Seluruh {len(scenarios)} sheet simulasi memiliki tepat 100 iterasi.",
            f'=IF(AND({count_expr}),"LULUS","GAGAL")',
            all(len(sim_results[sc["code"]]["rows"]) == 100 for sc in scenarios),
        ),
        (
            "% Tepat Waktu + % Terlambat = 100% di seluruh baris tabel.",
            f'=IF(SUMPRODUCT(ABS((E{b_hdr_r + 1}:E{b_end_r}+F{b_hdr_r + 1}:F{b_end_r})-1))<0.0001,"LULUS","GAGAL")',
            all(abs(sim_results[sc["code"]]["p_ontime"] + sim_results[sc["code"]]["p_late5"] - 1.0) < 1e-4 for sc in scenarios),
        ),
        (
            "Nilai Min ≤ Rata-rata ≤ Maks di seluruh baris tabel.",
            f'=IF(AND(SUMPRODUCT((K{b_hdr_r + 1}:K{b_end_r}<=I{b_hdr_r + 1}:I{b_end_r})*1)={n_disp},SUMPRODUCT((I{b_hdr_r + 1}:I{b_end_r}<=L{b_hdr_r + 1}:L{b_end_r})*1)={n_disp}),"LULUS","GAGAL")',
            all(sim_results[sc["code"]]["min_selesai"] <= sim_results[sc["code"]]["avg_selesai"] <= sim_results[sc["code"]]["max_selesai"] for sc in scenarios),
        ),
        (
            "Probabilitas eskalasi P(>10% T) ≤ P(>5% T) di seluruh baris tabel.",
            f'=IF(SUMPRODUCT((H{b_hdr_r + 1}:H{b_end_r}<=F{b_hdr_r + 1}:F{b_end_r})*1)={n_disp},"LULUS","GAGAL")',
            all(sim_results[sc["code"]]["p_late10"] <= sim_results[sc["code"]]["p_late5"] for sc in scenarios),
        ),
        (
            "Monotonisitas CR: P(CR 0–5%) ≤ P(S0 10%) ≤ P(CR 20–25%).",
            f'=IF(AND(F{r_crl}<=F{r_s0},F{r_s0}<=F{r_crh}),"LULUS","GAGAL")',
            sim_results["CR_Rendah"]["p_late5"] <= sim_results["S0"]["p_late5"] <= sim_results["CR_Tinggi"]["p_late5"],
        ),
        (
            "Monotonisitas Mitigasi Risiko: P(f 0,10–0,20) ≤ P(S0 0,40) ≤ P(f 0,80–1,00).",
            f'=IF(AND(F{r_ml}<=F{r_s0},F{r_s0}<=F{r_mh}),"LULUS","GAGAL")',
            sim_results["Mit_Kuat"]["p_late5"] <= sim_results["S0"]["p_late5"] <= sim_results["Mit_Lemah"]["p_late5"],
        ),
    ]
    for ci_idx, (desc, fchk, passed) in enumerate(checks):
        rr = c_sec_r + 2 + ci_idx
        ws_res.cell(row=rr, column=1, value=ci_idx + 1)
        ws_res.cell(row=rr, column=2, value=desc)
        ws_res.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=5)
        cs = ws_res.cell(row=rr, column=6, value=fchk)
        txt = "LULUS" if passed else "GAGAL"
        rcache("Hasil_dan_Perbandingan", f"F{rr}", txt)
        style_row(ws_res, rr, 1, 6, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_res.cell(row=rr, column=2).alignment = AL_LEFT
        cs.fill = FILL_OK if passed else FILL_BAD
        cs.font = F_OK if passed else F_BAD

    ch2 = BarChart()
    ch2.type = "col"
    ch2.grouping = "clustered"
    ch2.title = f"Perbandingan P(Telat) Antar-Skenario ({code_sp})"
    ch2.y_axis.title = "Probabilitas"
    ch2.y_axis.number_format = "0%"
    ch2.y_axis.scaling.min = 0
    ch2.y_axis.scaling.max = 1
    ch2.add_data(Reference(ws_res, min_col=6, min_row=b_hdr_r, max_row=b_end_r), titles_from_data=True)
    ch2.add_data(Reference(ws_res, min_col=8, min_row=b_hdr_r, max_row=b_end_r), titles_from_data=True)
    ch2.set_categories(Reference(ws_res, min_col=1, min_row=b_hdr_r + 1, max_row=b_end_r))
    ch2.series[0].graphicalProperties.solidFill = "C0504D"
    ch2.series[1].graphicalProperties.solidFill = "F79646"
    ch2.width = 16.5
    ch2.height = 8.2
    ws_res.add_chart(ch2, f"G{c_sec_r}")

    # Bagian D: Tabel Bantu Distribusi Frekuensi untuk rumus hidup Modus kolom M
    max_d_col = 3 + len(scenarios)
    ws_res.cell(row=d_tbl_start, column=1, value=f"D. Distribusi Frekuensi ({bin_w} Hari) per Skenario — Sumber Rumus Hidup Modus Kolom M")
    ws_res.merge_cells(start_row=d_tbl_start, start_column=1, end_row=d_tbl_start, end_column=max_d_col)
    style_row(ws_res, d_tbl_start, 1, max_d_col, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    for ci, h in enumerate(["Rentang (hari)", "Batas Bawah", "Batas Atas"] + [sc["code"] for sc in scenarios], 1):
        ws_res.cell(row=d_hdr_r, column=ci, value=h)
    style_row(ws_res, d_hdr_r, 1, max_d_col, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)

    for bi, (lbl, lo, hi) in enumerate(bins_d):
        rr = d_data_start + bi
        ws_res.cell(row=rr, column=1, value=lbl)
        ws_res.cell(row=rr, column=2, value=lo).number_format = "0"
        ws_res.cell(row=rr, column=3, value=hi).number_format = "0"
        for si, sc in enumerate(scenarios):
            sn = sc["sheet"]
            vals = [x["selesai"] for x in sim_results[sc["code"]]["rows"]]
            if bi < len(bins_d) - 1:
                fc = f'=COUNTIFS({sn}!$B$4:$B$103,">="&$B{rr},{sn}!$B$4:$B$103,"<"&$C{rr})'
                cnt = sum(1 for v in vals if lo <= v < hi)
            else:
                fc = f'=COUNTIFS({sn}!$B$4:$B$103,">="&$B{rr})'
                cnt = sum(1 for v in vals if v >= lo)
            ws_res.cell(row=rr, column=4 + si, value=fc).number_format = "0"
            rcache("Hasil_dan_Perbandingan", f"{get_column_letter(4 + si)}{rr}", cnt)
        style_row(ws_res, rr, 1, max_d_col, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)

    tot_r = d_data_end + 1
    ws_res.cell(row=tot_r, column=1, value="Total")
    for si in range(len(scenarios)):
        cl = get_column_letter(4 + si)
        ws_res.cell(row=tot_r, column=4 + si, value=f"=SUM({cl}{d_data_start}:{cl}{d_data_end})").number_format = "0"
        rcache("Hasil_dan_Perbandingan", f"{cl}{tot_r}", N_ITER)
    style_row(ws_res, tot_r, 1, max_d_col, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)

    for col, w in [("A", 34), ("B", 25), ("C", 38), ("D", 11), ("E", 12), ("F", 14), ("G", 11), ("H", 12), ("I", 12), ("J", 11), ("K", 11), ("L", 11), ("M", 18)]:
        ws_res.column_dimensions[col].width = w
    ws_res.freeze_panes = "A4"

    out_path = OUT_DIR / f"PRE-02_Simulasi_P0{idx}.xlsx"
    wb.save(out_path)
    inject_cached_values(out_path, cache_map)

    size_kb = out_path.stat().st_size / 1024.0
    chk_status = ["LULUS" if c[2] else "GAGAL" for c in checks]
    print(f"[{code_sp}] {out_path.name} ({size_kb:.1f} KB) | T={t_plan:.0f} | Akt={n_act} | Rk={n_rk} | S0 P(>5%T)={s0['p_late5']*100:.1f}% | Checks={chk_status}")

    # Return summary bundle for Master Rekap
    summary_rows = []
    for kind, si, dcode, dname, dx, _, grp in display_rows:
        sc_obj = scenarios[si]
        sr = sim_results[sc_obj["code"]]
        summary_rows.append(
            {
                "sp": code_sp,
                "sp_title": meta["title"],
                "code": dcode,
                "name": dname,
                "x_desc": dx,
                "group": grp,
                "kind": kind,
                "t_plan": t_plan,
                "t_det": sr["t_det"],
                "n_act": n_act,
                "n_res": len(resources),
                "n_risk": n_rk,
                "cr_min": sc_obj["cr_min"],
                "cr_max": sc_obj["cr_max"],
                "f_min": sc_obj["f_min"],
                "f_max": sc_obj["f_max"],
                "p_ontime": sr["p_ontime"],
                "p_late5": sr["p_late5"],
                "delta_p": sr["p_late5"] - s0["p_late5"],
                "p_late10": sr["p_late10"],
                "se_p5": sr["se_p5"],
                "avg_selesai": sr["avg_selesai"],
                "med_selesai": sr["med_selesai"],
                "avg_delay": sr["avg_delay"],
                "min_selesai": sr["min_selesai"],
                "max_selesai": sr["max_selesai"],
                "mode_str": mode_strs[sc_obj["code"]],
                "avg_pcr": sr["avg_pcr"],
                "avg_fmit": sr["avg_fmit"],
            }
        )
    return summary_rows


def build_master_rekap(all_rows: list[dict]):
    wb = openpyxl.Workbook()
    cache_map: dict[str, dict[str, tuple[str | None, str]]] = {}

    def rcache(sn: str, coord: str, val):
        if isinstance(val, str):
            cache_map.setdefault(sn, {})[coord] = ("str", val)
        elif isinstance(val, (int, float)):
            cache_map.setdefault(sn, {})[coord] = (None, repr(float(val)) if isinstance(val, float) else str(val))

    # Sheet 1: README
    ws_rm = wb.active
    ws_rm.title = "README"
    ws_rm["A1"] = "PRE-02 — Rekap Eksekutif 8 Subproyek Super ERP Farm Nation Enterprise"
    ws_rm["A1"].font = F_TITLE
    ws_rm.merge_cells("A1:D1")
    ws_rm["A2"] = "Konsolidasi seluruh hasil simulasi P-FNE-01 s.d. P-FNE-08 (100 iterasi per skenario, Common Random Numbers, revisi bimbingan Pak Yaqin mp-new-01.m4a)."
    ws_rm["A2"].font = F_SUB
    ws_rm.merge_cells("A2:D2")

    ws_rm.cell(row=4, column=1, value="Subproyek")
    ws_rm.cell(row=4, column=2, value="Nama Modul")
    ws_rm.cell(row=4, column=3, value="Akt / Org / Risiko")
    ws_rm.cell(row=4, column=4, value="Berkas Simulasi Rinci (100% Rumus Hidup)")
    style_row(ws_rm, 4, 1, 4, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    for idx in range(1, 9):
        sp = f"P-FNE-0{idx}"
        s0_r = next(x for x in all_rows if x["sp"] == sp and x["code"] == "S0")
        rr = 4 + idx
        ws_rm.cell(row=rr, column=1, value=sp)
        ws_rm.cell(row=rr, column=2, value=s0_r["sp_title"])
        ws_rm.cell(row=rr, column=3, value=f"{s0_r['n_act']} / {s0_r['n_res']} / {s0_r['n_risk']}")
        ws_rm.cell(row=rr, column=4, value=f"PRE-02_Simulasi_P0{idx}.xlsx")
        style_row(ws_rm, rr, 1, 4, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_rm.cell(row=rr, column=2).alignment = AL_LEFT
        ws_rm.cell(row=rr, column=4).alignment = AL_LEFT
    ws_rm.column_dimensions["A"].width = 14
    ws_rm.column_dimensions["B"].width = 36
    ws_rm.column_dimensions["C"].width = 20
    ws_rm.column_dimensions["D"].width = 34

    ws_rm.cell(row=14, column=1, value="Urutan Membaca")
    ws_rm.cell(row=14, column=2, value="Profil_8_Subproyek → Rekap_Baseline → Pengaruh_Resource → Pengaruh_CR_dan_Risiko → Matriks_Lengkap")
    ws_rm.merge_cells("B14:D14")
    style_row(ws_rm, 14, 1, 4, font=F_BODY, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    ws_rm.cell(row=14, column=1).font = F_BOLD
    ws_rm.row_dimensions[14].height = 24

    # Sheet 2: Profil_8_Subproyek (ringkasan naratif + metrik rumus hidup siap presentasi)
    SUBPROJECT_PROFILES = {
        1: {
            "fokus": "Pondasi Tier-0 Super ERP: IAM (Keycloak), API Gateway (Kong), Kafka Event Bus, Kubernetes, Audit Trail.",
            "tim": "16 org (DevOps 3, Backend 5, Frontend 3, Security 2, QA 2, PM 1)",
            "struktur": "Paralel multi-role",
            "poin": "CR-driven (+83%) & resource non-linear: DevOps jenuh di 2 org (100%→39%→39%), Backend turun bertahap 100%→48%→39%.",
        },
        2: {
            "fokus": "Operasional pertanian & peternakan: GIS/lahan, siklus tanam, panen, ternak, mobile offline-first (Flutter).",
            "tim": "15 org (Backend 4, Frontend 2, QA 2, Mobile 1, PM, PO, Tech/QA Lead, BA, dll.)",
            "struktur": "Paralel sangat granular",
            "poin": "Paling aman di S0 (1,0%, T=232h, 9 risiko/153 akt), tapi bottleneck parah di Backend=1 & QA=1 (100%) dan rentan CR (+73%).",
        },
        3: {
            "fokus": "Rantai pasok & pengadaan: supplier, PO, inventori, multi-gudang, QC, traceability batch/lot.",
            "tim": "1 Tim Scrum (normal PMP-03; cabang sprint dapat diparalelkan)",
            "struktur": "Paralelisasi sprint",
            "poin": "Satu-satunya proyek yang keterlambatannya turun ke 0% jika tim ditambah (2 tim → 160h, 3 tim → 150h vs T=220h).",
        },
        4: {
            "fokus": "Produksi & manufaktur agrikultur: MRP Engine, BOM multi-level, eksekusi produksi, costing, aset, SCADA/OPC-UA.",
            "tim": "1 Tim Scrum (rantai milestone M2–M7 berurutan)",
            "struktur": "Sekuensial makro",
            "poin": "Paling rawan terlambat (S0=98%, 3,00 risiko/akt); tambah tim 0% efek, mitigasi kuat pun masih 60%. Wajib mitigasi + restrukturisasi.",
        },
        5: {
            "fokus": "Penjualan omnichannel, CRM, marketplace, logistik/cold chain, dan portal pelanggan.",
            "tim": "1 Tim Scrum (14 sprint/milestone berantai)",
            "struktur": "Sekuensial sprint",
            "poin": "Jumlah risiko terbanyak (29 risiko); tambah tim 0% efek, paling responsif terhadap mitigasi risiko (ΔRisiko=+83%: 15%→98%).",
        },
        6: {
            "fokus": "Keuangan korporat (GL, auto-journal, PSAK 69 aset biologis, three-way matching) & HCM/payroll.",
            "tim": "2 Tim (1 Tim Inti di jalur kritis + 1 Tim Frontend paralel di M6)",
            "struktur": "Jalur kritis sekuensial",
            "poin": "Jalur kritis Tim Inti berurutan sehingga tambah Tim Inti tidak membantu; sensitivitas seimbang antara risiko (+65%) & CR (+58%).",
        },
        7: {
            "fokus": "Analitik & keputusan: Data Lake/ClickHouse, ETL/CDC, Dashboard KPI, 5 Model AI/ML, Knowledge Graph Neo4j, What-If.",
            "tim": "18 org (Backend 3, Data Eng 3, Data Scientist, ML/KG Eng, Frontend, QA 2, dll.)",
            "struktur": "Paralel multi-role",
            "poin": "S0 terkendali (15%), tapi sangat rapuh bila Backend<3 (Backend 1 & 2 tetap 100%); Data Eng 100%→53%→15%; dominan CR (+82%).",
        },
        8: {
            "fokus": "Teknologi otonom: sensor IoT (MQTT/LoRaWAN), Digital Twin, simulasi panen, Rule Engine (Drools).",
            "tim": "21 org (Pool IoT/Twin/Auto @2, Sim, Lead, Frontend, QA, BA, PM)",
            "struktur": "Jalur kritis sekuensial",
            "poin": "Basis kalibrasi f=0,40 (PMP-08 §9.6.2, S0=+3,41h≈+5,5%T). 19 aktivitas kritis berantai → tambah pool 0% efek; fokus mitigasi (+78%).",
        },
    }

    ws_pf = wb.create_sheet("Profil_8_Subproyek")
    ws_pf["A1"] = "Profil, Perbedaan Arsitektur, & Poin Penjelasan 8 Subproyek (P-FNE-01 s.d. P-FNE-08)"
    ws_pf["A1"].font = F_TITLE
    ws_pf.merge_cells("A1:M1")
    ws_pf["A2"] = "Lembar panduan cepat untuk mengamati perbedaan struktur tim, dependensi, risiko, dan pemicu keterlambatan. Seluruh angka terhubung dengan rumus hidup ke Rekap_Baseline & Pengaruh_CR_dan_Risiko."
    ws_pf["A2"].font = F_SUB
    ws_pf.merge_cells("A2:M2")

    pf_hdr = [
        "Subproyek", "Nama Modul", "Fokus Fungsi & Teknologi Utama",
        "Akt", "Risiko", "Rasio Rk/Akt", "Baseline T",
        "Komposisi Tim / Peran Kunci", "Struktur Jadwal",
        "S0 Telat >5%T", "ΔCR", "ΔRisiko", "Profil Dominan & Poin Penjelasan",
    ]
    for ci, h in enumerate(pf_hdr, 1):
        ws_pf.cell(row=4, column=ci, value=h)
    style_row(ws_pf, 4, 1, 13, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    ws_pf.row_dimensions[4].height = 28

    for idx in range(1, 9):
        sp = f"P-FNE-0{idx}"
        rr = 4 + idx
        s0 = next(x for x in all_rows if x["sp"] == sp and x["code"] == "S0")
        mp = {x["code"]: x["p_late5"] for x in all_rows if x["sp"] == sp}
        prof = SUBPROJECT_PROFILES[idx]
        dcr = mp["CR_Tinggi"] - mp["CR_Rendah"]
        drk = mp["Mit_Lemah"] - mp["Mit_Kuat"]

        ws_pf.cell(row=rr, column=1, value=sp)
        ws_pf.cell(row=rr, column=2, value=s0["sp_title"])
        ws_pf.cell(row=rr, column=3, value=prof["fokus"])
        ws_pf.cell(row=rr, column=4, value=f"=Rekap_Baseline!C{rr}").number_format = "0"
        rcache("Profil_8_Subproyek", f"D{rr}", s0["n_act"])
        ws_pf.cell(row=rr, column=5, value=f"=Rekap_Baseline!D{rr}").number_format = "0"
        rcache("Profil_8_Subproyek", f"E{rr}", s0["n_risk"])
        ws_pf.cell(row=rr, column=6, value=f"=E{rr}/D{rr}").number_format = "0.00"
        rcache("Profil_8_Subproyek", f"F{rr}", s0["n_risk"] / s0["n_act"])
        ws_pf.cell(row=rr, column=7, value=f"=Rekap_Baseline!E{rr}").number_format = "0"
        rcache("Profil_8_Subproyek", f"G{rr}", s0["t_plan"])
        ws_pf.cell(row=rr, column=8, value=prof["tim"])
        ws_pf.cell(row=rr, column=9, value=prof["struktur"])
        ws_pf.cell(row=rr, column=10, value=f"=Rekap_Baseline!G{rr}").number_format = "0.0%"
        rcache("Profil_8_Subproyek", f"J{rr}", s0["p_late5"])
        ws_pf.cell(row=rr, column=11, value=f"=Pengaruh_CR_dan_Risiko!E{rr}").number_format = "+0.0%;-0.0%;0.0%"
        rcache("Profil_8_Subproyek", f"K{rr}", dcr)
        ws_pf.cell(row=rr, column=12, value=f"=Pengaruh_CR_dan_Risiko!H{rr}").number_format = "+0.0%;-0.0%;0.0%"
        rcache("Profil_8_Subproyek", f"L{rr}", drk)
        ws_pf.cell(row=rr, column=13, value=prof["poin"])

        style_row(ws_pf, rr, 1, 13, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_pf.cell(row=rr, column=1).font = F_BOLD
        for ci_left in (2, 3, 8, 9, 13):
            ws_pf.cell(row=rr, column=ci_left).alignment = AL_LEFT
        ws_pf.cell(row=rr, column=10).font = F_BOLD
        ws_pf.cell(row=rr, column=10).fill = FILL_BAD if s0["p_late5"] >= 0.5 else (FILL_HDR_WARN if s0["p_late5"] >= 0.25 else FILL_OK)
        ws_pf.row_dimensions[rr].height = 52

    ws_pf.cell(row=14, column=1, value="Pengelompokan Besar (Panduan Penjelasan Cepat)")
    ws_pf.merge_cells("A14:M14")
    style_row(ws_pf, 14, 1, 13, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)

    grp_cols = [(1, 2, "Kelompok"), (3, 4, "Subproyek"), (5, 9, "Ciri Arsitektur & Sensitivitas"), (10, 13, "Implikasi Manajerial")]
    for c1, c2, h in grp_cols:
        ws_pf.cell(row=15, column=c1, value=h)
        ws_pf.merge_cells(start_row=15, start_column=c1, end_row=15, end_column=c2)
    style_row(ws_pf, 15, 1, 13, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)

    grp_data = [
        (
            "Paralel Multi-Role & Resource-Sensitive",
            "P-FNE-01, 02, 03, 07",
            "Aktivitas paralel / bercabang sehingga antrean resource sangat menentukan. Kekurangan peran kunci mendorong keterlambatan ke 100% (atau turun ke 0% di P-FNE-03 saat 2 tim), dengan titik jenuh non-linear (DevOps=2 di P-FNE-01).",
            "Fokus alokasi tepat di titik bottleneck (Backend, QA, Data Engineer, atau paralelisasi Tim Scrum di P-FNE-03) dan disiplin Change Control karena ΔCR tinggi (+67% s.d. +83%).",
        ),
        (
            "Sekuensial & Risk-Driven",
            "P-FNE-04, 05, 06, 08",
            "Rantai milestone/sprint berurutan (jalur kritis linier) dan kepadatan risiko tinggi (hingga 3,00 risiko/akt di P-FNE-04). Penambahan tim paralel tidak mengubah hasil (0% efek).",
            "Prioritaskan mitigasi risiko aktif (ΔRisiko +40% s.d. +83%), pengendalian CR, serta restrukturisasi dependensi atau re-baselining bila rasio risiko/aktivitas ekstrem (P-FNE-04).",
        ),
    ]
    for k, (gname, gsp, gciri, gimp) in enumerate(grp_data):
        rr = 16 + k
        for (c1, c2, _), val in zip(grp_cols, (gname, gsp, gciri, gimp)):
            ws_pf.cell(row=rr, column=c1, value=val)
            ws_pf.merge_cells(start_row=rr, start_column=c1, end_row=rr, end_column=c2)
        style_row(ws_pf, rr, 1, 13, font=F_BODY, fill=FILL_OK if k == 0 else FILL_HDR_WARN, border=BORDER_CELL, align=AL_LEFT)
        ws_pf.cell(row=rr, column=1).font = F_BOLD
        ws_pf.cell(row=rr, column=3).font = F_BOLD
        ws_pf.cell(row=rr, column=3).alignment = AL_CENTER
        ws_pf.row_dimensions[rr].height = 44

    for col, w in [("A", 12), ("B", 26), ("C", 36), ("D", 7), ("E", 8), ("F", 11), ("G", 11), ("H", 32), ("I", 21), ("J", 13), ("K", 10), ("L", 10), ("M", 44)]:
        ws_pf.column_dimensions[col].width = w
    ws_pf.freeze_panes = "C5"

    # Sheet 3: Rekap_Baseline
    ws_bl = wb.create_sheet("Rekap_Baseline")
    ws_bl["A1"] = "Rekapitulasi Simulasi Baseline (S0) — Seluruh 8 Subproyek (100 Iterasi)"
    ws_bl["A1"].font = F_TITLE
    ws_bl.merge_cells("A1:L1")
    ws_bl["A2"] = "Kondisi normal masing-masing PMP (CR 10%, faktor mitigasi f = 0,40). Batas terlambat utama: > 5% T."
    ws_bl["A2"].font = F_SUB
    ws_bl.merge_cells("A2:L2")

    bl_hdr = ["Subproyek", "Modul", "Akt", "Risiko", "Baseline T", "Tepat Waktu", "Terlambat >5%T", "Eskalasi >10%T", "Avg Selesai", "Avg Telat", "Min – Maks", "Modus"]
    for ci, h in enumerate(bl_hdr, 1):
        ws_bl.cell(row=4, column=ci, value=h)
    style_row(ws_bl, 4, 1, 12, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    for idx in range(1, 9):
        s0 = next(x for x in all_rows if x["sp"] == f"P-FNE-0{idx}" and x["code"] == "S0")
        rr = 4 + idx
        ws_bl.cell(row=rr, column=1, value=s0["sp"])
        ws_bl.cell(row=rr, column=2, value=s0["sp_title"])
        ws_bl.cell(row=rr, column=3, value=s0["n_act"]).number_format = "0"
        ws_bl.cell(row=rr, column=4, value=s0["n_risk"]).number_format = "0"
        ws_bl.cell(row=rr, column=5, value=s0["t_plan"]).number_format = "0"
        ws_bl.cell(row=rr, column=6, value=f"=1-G{rr}").number_format = "0.0%"
        rcache("Rekap_Baseline", f"F{rr}", s0["p_ontime"])
        ws_bl.cell(row=rr, column=7, value=s0["p_late5"]).number_format = "0.0%"
        ws_bl.cell(row=rr, column=8, value=s0["p_late10"]).number_format = "0.0%"
        ws_bl.cell(row=rr, column=9, value=s0["avg_selesai"]).number_format = "0.00"
        ws_bl.cell(row=rr, column=10, value=f"=I{rr}-E{rr}").number_format = "0.00"
        rcache("Rekap_Baseline", f"J{rr}", s0["avg_delay"])
        ws_bl.cell(row=rr, column=11, value=f"{s0['min_selesai']:.2f} – {s0['max_selesai']:.2f}")
        ws_bl.cell(row=rr, column=12, value=s0["mode_str"])
        style_row(ws_bl, rr, 1, 12, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_bl.cell(row=rr, column=1).font = F_BOLD
        ws_bl.cell(row=rr, column=2).alignment = AL_LEFT
        ws_bl.cell(row=rr, column=7).font = F_BOLD
        ws_bl.cell(row=rr, column=7).fill = FILL_BAD if s0["p_late5"] >= 0.5 else (FILL_HDR_WARN if s0["p_late5"] >= 0.25 else FILL_OK)

    ws_bl.cell(row=14, column=1, value="Total (Akt/Risiko) & Rata-rata 8 Subproyek")
    ws_bl.merge_cells("A14:B14")
    ws_bl.cell(row=14, column=3, value="=SUM(C5:C12)").number_format = "0"
    ws_bl.cell(row=14, column=4, value="=SUM(D5:D12)").number_format = "0"
    ws_bl.cell(row=14, column=5, value="=AVERAGE(E5:E12)").number_format = "0.0"
    ws_bl.cell(row=14, column=6, value="=AVERAGE(F5:F12)").number_format = "0.0%"
    ws_bl.cell(row=14, column=7, value="=AVERAGE(G5:G12)").number_format = "0.0%"
    ws_bl.cell(row=14, column=8, value="=AVERAGE(H5:H12)").number_format = "0.0%"
    ws_bl.cell(row=14, column=9, value="=AVERAGE(I5:I12)").number_format = "0.00"
    ws_bl.cell(row=14, column=10, value="=AVERAGE(J5:J12)").number_format = "0.00"
    s0_list = [x for x in all_rows if x["code"] == "S0"]
    rcache("Rekap_Baseline", "C14", sum(x["n_act"] for x in s0_list))
    rcache("Rekap_Baseline", "D14", sum(x["n_risk"] for x in s0_list))
    rcache("Rekap_Baseline", "E14", statistics.mean(x["t_plan"] for x in s0_list))
    rcache("Rekap_Baseline", "F14", statistics.mean(x["p_ontime"] for x in s0_list))
    rcache("Rekap_Baseline", "G14", statistics.mean(x["p_late5"] for x in s0_list))
    rcache("Rekap_Baseline", "H14", statistics.mean(x["p_late10"] for x in s0_list))
    rcache("Rekap_Baseline", "I14", statistics.mean(x["avg_selesai"] for x in s0_list))
    rcache("Rekap_Baseline", "J14", statistics.mean(x["avg_delay"] for x in s0_list))
    style_row(ws_bl, 14, 1, 12, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)

    ch_bl = BarChart()
    ch_bl.type = "col"
    ch_bl.grouping = "clustered"
    ch_bl.title = "Probabilitas Keterlambatan Baseline (S0) — 8 Subproyek"
    ch_bl.y_axis.number_format = "0%"
    ch_bl.y_axis.scaling.min = 0
    ch_bl.y_axis.scaling.max = 1
    ch_bl.add_data(Reference(ws_bl, min_col=7, min_row=4, max_row=12), titles_from_data=True)
    ch_bl.add_data(Reference(ws_bl, min_col=8, min_row=4, max_row=12), titles_from_data=True)
    ch_bl.set_categories(Reference(ws_bl, min_col=1, min_row=5, max_row=12))
    ch_bl.series[0].graphicalProperties.solidFill = "C0504D"
    ch_bl.series[1].graphicalProperties.solidFill = "F79646"
    ch_bl.width = 21
    ch_bl.height = 9
    ws_bl.add_chart(ch_bl, "A16")
    for col, w in [("A", 12), ("B", 34), ("C", 8), ("D", 8), ("E", 11), ("F", 13), ("G", 14), ("H", 14), ("I", 12), ("J", 11), ("K", 18), ("L", 19)]:
        ws_bl.column_dimensions[col].width = w

    # Sheet 3: Pengaruh_Resource
    ws_rs = wb.create_sheet("Pengaruh_Resource")
    ws_rs["A1"] = "Pengaruh Variasi Jumlah Sumber Daya (1, 2, 3 Orang/Tim) Terhadap Keterlambatan"
    ws_rs["A1"].font = F_TITLE
    ws_rs.merge_cells("A1:K1")
    ws_rs["A2"] = "Seluruh skenario resource diuji dengan CR 10% dan f = 0,40 (100 iterasi, Common Random Numbers)."
    ws_rs["A2"].font = F_SUB
    ws_rs.merge_cells("A2:K2")

    rs_hdr = ["Subproyek", "Kelompok", "Kode", "Skenario Resource", "Determ. (h)", "Tepat Waktu", "Terlambat >5%T", "ΔP vs S0", "Eskalasi >10%T", "Avg Selesai", "Avg Telat"]
    for ci, h in enumerate(rs_hdr, 1):
        ws_rs.cell(row=4, column=ci, value=h)
    style_row(ws_rs, 4, 1, 11, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    res_rows = [x for x in all_rows if x["group"] == "baseline" or x["group"].startswith("resource_")]
    s0_res_row_map: dict[str, int] = {}
    p1_res_row_map: dict[str, int] = {}
    for i, x in enumerate(res_rows):
        rr = 5 + i
        if x["code"] == "S0":
            s0_res_row_map[x["sp"]] = rr
        if x["sp"] == "P-FNE-01":
            p1_res_row_map[x["code"]] = rr
    for i, x in enumerate(res_rows):
        rr = 5 + i
        ws_rs.cell(row=rr, column=1, value=x["sp"])
        ws_rs.cell(row=rr, column=2, value=x["group"])
        ws_rs.cell(row=rr, column=3, value=x["code"])
        ws_rs.cell(row=rr, column=4, value=x["name"])
        ws_rs.cell(row=rr, column=5, value=x["t_det"]).number_format = "0.0"
        ws_rs.cell(row=rr, column=6, value=f"=1-G{rr}").number_format = "0.0%"
        rcache("Pengaruh_Resource", f"F{rr}", x["p_ontime"])
        ws_rs.cell(row=rr, column=7, value=x["p_late5"]).number_format = "0.0%"
        ws_rs.cell(row=rr, column=8, value=f"=G{rr}-$G${s0_res_row_map[x['sp']]}").number_format = "+0.0%;-0.0%;0.0%"
        rcache("Pengaruh_Resource", f"H{rr}", x["delta_p"])
        ws_rs.cell(row=rr, column=9, value=x["p_late10"]).number_format = "0.0%"
        ws_rs.cell(row=rr, column=10, value=x["avg_selesai"]).number_format = "0.00"
        ws_rs.cell(row=rr, column=11, value=x["avg_delay"]).number_format = "0.00"
        style_row(ws_rs, rr, 1, 11, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_rs.cell(row=rr, column=4).alignment = AL_LEFT
        if x["code"] == "S0":
            ws_rs.cell(row=rr, column=1).fill = FILL_HDR
            ws_rs.cell(row=rr, column=7).fill = FILL_HDR
            ws_rs.cell(row=rr, column=7).font = F_BOLD

    # Chart khusus P-FNE-01 DevOps 1-2-3 & Backend 1-2-3
    ws_rs.cell(row=len(res_rows) + 7, column=1, value="Ringkasan Kurva P-FNE-01 (1 vs 2 vs 3 Orang)")
    ws_rs.merge_cells(start_row=len(res_rows) + 7, start_column=1, end_row=len(res_rows) + 7, end_column=3)
    style_row(ws_rs, len(res_rows) + 7, 1, 3, font=F_SEC, fill=FILL_SOFT, border=BORDER_CELL, align=AL_LEFT)
    cr_r0 = len(res_rows) + 8
    ws_rs.cell(row=cr_r0, column=1, value="Jumlah Orang")
    ws_rs.cell(row=cr_r0, column=2, value="DevOps P(>5%T)")
    ws_rs.cell(row=cr_r0, column=3, value="Backend P(>5%T)")
    style_row(ws_rs, cr_r0, 1, 3, font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    p1_map = {x["code"]: x["p_late5"] for x in all_rows if x["sp"] == "P-FNE-01"}
    for idx_k, (lbl, dk, bk) in enumerate([("1 Orang", "R1_DevOps1", "R2_Backend1"), ("2 Orang", "R1_DevOps2", "R2_Backend2"), ("3 Orang (S0)", "S0", "S0")]):
        rr = cr_r0 + 1 + idx_k
        ws_rs.cell(row=rr, column=1, value=lbl)
        ws_rs.cell(row=rr, column=2, value=f"=G{p1_res_row_map[dk]}").number_format = "0.0%"
        rcache("Pengaruh_Resource", f"B{rr}", p1_map[dk])
        ws_rs.cell(row=rr, column=3, value=f"=G{p1_res_row_map[bk]}").number_format = "0.0%"
        rcache("Pengaruh_Resource", f"C{rr}", p1_map[bk])
        style_row(ws_rs, rr, 1, 3, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)

    ch_p1 = BarChart()
    ch_p1.type = "col"
    ch_p1.grouping = "clustered"
    ch_p1.title = "P-FNE-01: Pengaruh Jumlah DevOps & Backend (1, 2, 3 Orang)"
    ch_p1.y_axis.number_format = "0%"
    ch_p1.y_axis.scaling.min = 0
    ch_p1.y_axis.scaling.max = 1
    ch_p1.add_data(Reference(ws_rs, min_col=2, min_row=cr_r0, max_row=cr_r0 + 3), titles_from_data=True)
    ch_p1.add_data(Reference(ws_rs, min_col=3, min_row=cr_r0, max_row=cr_r0 + 3), titles_from_data=True)
    ch_p1.set_categories(Reference(ws_rs, min_col=1, min_row=cr_r0 + 1, max_row=cr_r0 + 3))
    ch_p1.series[0].graphicalProperties.solidFill = "4472C4"
    ch_p1.series[1].graphicalProperties.solidFill = "C0504D"
    ch_p1.width = 15
    ch_p1.height = 7.5
    ws_rs.add_chart(ch_p1, f"E{cr_r0 - 1}")
    for col, w in [("A", 12), ("B", 18), ("C", 14), ("D", 28), ("E", 12), ("F", 13), ("G", 14), ("H", 11), ("I", 14), ("J", 12), ("K", 11)]:
        ws_rs.column_dimensions[col].width = w

    # Sheet 4: Pengaruh_CR_dan_Risiko
    ws_cr = wb.create_sheet("Pengaruh_CR_dan_Risiko")
    ws_cr["A1"] = "Pengaruh Rentang Acak Change Request & Mitigasi Risiko — 8 Subproyek"
    ws_cr["A1"].font = F_TITLE
    ws_cr.merge_cells("A1:H1")
    ws_cr["A2"] = "Seluruh skenario memakai kapasitas resource baseline masing-masing subproyek (100 iterasi, Common Random Numbers)."
    ws_cr["A2"].font = F_SUB
    ws_cr.merge_cells("A2:H2")

    cr_hdr = ["Subproyek", "CR 0%–5%", "Baseline (CR 10%, f=0,40)", "CR 20%–25%", "ΔCR (Tinggi−Rendah)", "Mitigasi 10%–20%", "Minim Mitigasi 80%–100%", "ΔRisiko (Minim−Kuat)"]
    for ci, h in enumerate(cr_hdr, 1):
        ws_cr.cell(row=4, column=ci, value=h)
    style_row(ws_cr, 4, 1, 8, font=F_HDR, fill=FILL_HDR_ALT, border=BORDER_HDR, align=AL_CENTER)
    for idx in range(1, 9):
        sp = f"P-FNE-0{idx}"
        mp = {x["code"]: x["p_late5"] for x in all_rows if x["sp"] == sp}
        rr = 4 + idx
        ws_cr.cell(row=rr, column=1, value=sp)
        ws_cr.cell(row=rr, column=2, value=mp["CR_Rendah"]).number_format = "0.0%"
        ws_cr.cell(row=rr, column=3, value=mp["S0"]).number_format = "0.0%"
        ws_cr.cell(row=rr, column=4, value=mp["CR_Tinggi"]).number_format = "0.0%"
        ws_cr.cell(row=rr, column=5, value=f"=D{rr}-B{rr}").number_format = "+0.0%;-0.0%;0.0%"
        rcache("Pengaruh_CR_dan_Risiko", f"E{rr}", mp["CR_Tinggi"] - mp["CR_Rendah"])
        ws_cr.cell(row=rr, column=6, value=mp["Mit_Kuat"]).number_format = "0.0%"
        ws_cr.cell(row=rr, column=7, value=mp["Mit_Lemah"]).number_format = "0.0%"
        ws_cr.cell(row=rr, column=8, value=f"=G{rr}-F{rr}").number_format = "+0.0%;-0.0%;0.0%"
        rcache("Pengaruh_CR_dan_Risiko", f"H{rr}", mp["Mit_Lemah"] - mp["Mit_Kuat"])
        style_row(ws_cr, rr, 1, 8, font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_cr.cell(row=rr, column=1).font = F_BOLD
        ws_cr.cell(row=rr, column=3).fill = FILL_HDR
        ws_cr.cell(row=rr, column=2).fill = FILL_OK
        ws_cr.cell(row=rr, column=6).fill = FILL_OK
        ws_cr.cell(row=rr, column=4).fill = FILL_BAD
        ws_cr.cell(row=rr, column=7).fill = FILL_BAD

    ws_cr.cell(row=14, column=1, value="Rata-rata 8 Subproyek")
    cr_avg_vals = {}
    for col_i, key_fn in [
        (2, lambda mp: mp["CR_Rendah"]),
        (3, lambda mp: mp["S0"]),
        (4, lambda mp: mp["CR_Tinggi"]),
        (5, lambda mp: mp["CR_Tinggi"] - mp["CR_Rendah"]),
        (6, lambda mp: mp["Mit_Kuat"]),
        (7, lambda mp: mp["Mit_Lemah"]),
        (8, lambda mp: mp["Mit_Lemah"] - mp["Mit_Kuat"]),
    ]:
        cl = get_column_letter(col_i)
        nf = "+0.0%;-0.0%;0.0%" if col_i in (5, 8) else "0.0%"
        ws_cr.cell(row=14, column=col_i, value=f"=AVERAGE({cl}5:{cl}12)").number_format = nf
        avg_v = statistics.mean(
            key_fn({x["code"]: x["p_late5"] for x in all_rows if x["sp"] == f"P-FNE-0{idx}"})
            for idx in range(1, 9)
        )
        cr_avg_vals[cl] = avg_v
        rcache("Pengaruh_CR_dan_Risiko", f"{cl}14", avg_v)
    style_row(ws_cr, 14, 1, 8, font=F_BOLD, fill=FILL_SOFT, border=BORDER_HDR, align=AL_CENTER)
    ws_cr.cell(row=14, column=1).alignment = AL_LEFT

    ch_cr = BarChart()
    ch_cr.type = "col"
    ch_cr.grouping = "clustered"
    ch_cr.title = "Pengaruh Rentang CR (0–5% vs 10% vs 20–25%) — 8 Subproyek"
    ch_cr.y_axis.number_format = "0%"
    ch_cr.y_axis.scaling.min = 0
    ch_cr.y_axis.scaling.max = 1
    for ci, col_rgb in [(2, "70AD47"), (3, "4472C4"), (4, "C0504D")]:
        ch_cr.add_data(Reference(ws_cr, min_col=ci, min_row=4, max_row=12), titles_from_data=True)
        ch_cr.series[-1].graphicalProperties.solidFill = col_rgb
    ch_cr.set_categories(Reference(ws_cr, min_col=1, min_row=5, max_row=12))
    ch_cr.width = 18
    ch_cr.height = 8.5
    ws_cr.add_chart(ch_cr, "A16")

    ch_rk = BarChart()
    ch_rk.type = "col"
    ch_rk.grouping = "clustered"
    ch_rk.title = "Pengaruh Mitigasi Risiko (10–20% vs 40% vs 80–100%) — 8 Subproyek"
    ch_rk.y_axis.number_format = "0%"
    ch_rk.y_axis.scaling.min = 0
    ch_rk.y_axis.scaling.max = 1
    for ci, col_rgb in [(6, "70AD47"), (3, "4472C4"), (7, "C0504D")]:
        ch_rk.add_data(Reference(ws_cr, min_col=ci, min_row=4, max_row=12), titles_from_data=True)
        ch_rk.series[-1].graphicalProperties.solidFill = col_rgb
    ch_rk.set_categories(Reference(ws_cr, min_col=1, min_row=5, max_row=12))
    ch_rk.width = 18
    ch_rk.height = 8.5
    ws_cr.add_chart(ch_rk, "A34")

    for col, w in [("A", 22), ("B", 13), ("C", 24), ("D", 14), ("E", 19), ("F", 18), ("G", 23), ("H", 20)]:
        ws_cr.column_dimensions[col].width = w

    # Sheet 5: Matriks_Lengkap (siap salin ke paper)
    ws_ml = wb.create_sheet("Matriks_Lengkap")
    ml_hdr = ["Subproyek", "Kode", "Nama Skenario", "Variabel Bebas (X)", "CR Min", "CR Maks", "f Min", "f Maks", "T Base", "Determ.", "Tepat Waktu", "Terlambat >5%T", "ΔP vs S0", "Telat >10%T", "Avg Selesai", "Avg Telat", "Min", "Maks", "Modus"]
    for ci, h in enumerate(ml_hdr, 1):
        ws_ml.cell(row=1, column=ci, value=h)
    style_row(ws_ml, 1, 1, len(ml_hdr), font=F_HDR, fill=FILL_HDR, border=BORDER_HDR, align=AL_CENTER)
    ml_s0_row_map: dict[str, int] = {}
    for i, x in enumerate(all_rows):
        if x["code"] == "S0":
            ml_s0_row_map[x["sp"]] = 2 + i
    for i, x in enumerate(all_rows):
        rr = 2 + i
        ws_ml.cell(row=rr, column=1, value=x["sp"])
        ws_ml.cell(row=rr, column=2, value=x["code"])
        ws_ml.cell(row=rr, column=3, value=x["name"])
        ws_ml.cell(row=rr, column=4, value=x["x_desc"])
        ws_ml.cell(row=rr, column=5, value=x["cr_min"]).number_format = "0.0%"
        ws_ml.cell(row=rr, column=6, value=x["cr_max"]).number_format = "0.0%"
        ws_ml.cell(row=rr, column=7, value=x["f_min"]).number_format = "0.00"
        ws_ml.cell(row=rr, column=8, value=x["f_max"]).number_format = "0.00"
        ws_ml.cell(row=rr, column=9, value=x["t_plan"]).number_format = "0"
        ws_ml.cell(row=rr, column=10, value=x["t_det"]).number_format = "0"
        ws_ml.cell(row=rr, column=11, value=f"=1-L{rr}").number_format = "0.0%"
        rcache("Matriks_Lengkap", f"K{rr}", x["p_ontime"])
        ws_ml.cell(row=rr, column=12, value=x["p_late5"]).number_format = "0.0%"
        ws_ml.cell(row=rr, column=13, value=f"=L{rr}-$L${ml_s0_row_map[x['sp']]}").number_format = "+0.0%;-0.0%;0.0%"
        rcache("Matriks_Lengkap", f"M{rr}", x["delta_p"])
        ws_ml.cell(row=rr, column=14, value=x["p_late10"]).number_format = "0.0%"
        ws_ml.cell(row=rr, column=15, value=x["avg_selesai"]).number_format = "0.00"
        ws_ml.cell(row=rr, column=16, value=f"=O{rr}-I{rr}").number_format = "0.00"
        rcache("Matriks_Lengkap", f"P{rr}", x["avg_delay"])
        ws_ml.cell(row=rr, column=17, value=x["min_selesai"]).number_format = "0.00"
        ws_ml.cell(row=rr, column=18, value=x["max_selesai"]).number_format = "0.00"
        ws_ml.cell(row=rr, column=19, value=x["mode_str"])
        style_row(ws_ml, rr, 1, len(ml_hdr), font=F_BODY, border=BORDER_CELL, align=AL_CENTER)
        ws_ml.cell(row=rr, column=3).alignment = AL_LEFT_NOWRAP
        ws_ml.cell(row=rr, column=4).alignment = AL_LEFT_NOWRAP
    ws_ml.freeze_panes = "D2"
    for col, w in [("A", 11), ("B", 13), ("C", 26), ("D", 38), ("E", 9), ("F", 9), ("G", 8), ("H", 8), ("I", 8), ("J", 9), ("K", 12), ("L", 13), ("M", 10), ("N", 12), ("O", 11), ("P", 10), ("Q", 9), ("R", 9), ("S", 18)]:
        ws_ml.column_dimensions[col].width = w

    out_rekap = OUT_DIR / "PRE-02_Rekap_8_Subproyek.xlsx"
    wb.save(out_rekap)
    inject_cached_values(out_rekap, cache_map)
    print(f"[REKAP] {out_rekap.name} ({out_rekap.stat().st_size / 1024:.1f} KB) | total baris={len(all_rows)}")


def main():
    all_rows = []
    for idx in range(1, 9):
        all_rows.extend(build_subproject_workbook(idx))
    build_master_rekap(all_rows)


if __name__ == "__main__":
    main()
