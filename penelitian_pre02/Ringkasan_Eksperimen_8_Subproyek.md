# Ringkasan Eksperimen 8 Subproyek (`P-FNE-01` s.d. `P-FNE-08`)

> **Dasar Pembaruan:** Revisi bimbingan Pak Yaqin (`mp-new-01.m4a`, 22 Des 2026) — perluasan ke **seluruh 8 subproyek** Super ERP Farm Nation Enterprise dari dokumen PMP resmi (`MP_sumber_data`), dengan **variasi bertingkat sumber daya (1, 2, 3 orang/tim)** serta **rentang acak per iterasi** untuk peluang *Change Request* (CR) dan faktor mitigasi risiko (`f`). Seluruh angka telah lolos **audit independen & perbaikan akurasi penuh** (lihat §5).

---

## 1. Berkas Aktif yang Dihasilkan

- **Rekap Eksekutif (buka ini dulu saat bimbingan):** [`spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx`](spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx) (`32,6 KB`, **6 sheet** + 4 grafik batang, termasuk tab khusus **`Profil_8_Subproyek`** dengan rumus hidup lintas-sheet).
- **8 Berkas Simulasi Rinci (100% rumus hidup + 6 cek otomatis `LULUS`):**
  `PRE-02_Simulasi_P01.xlsx` s.d. `PRE-02_Simulasi_P08.xlsx` di folder [`spreadsheet/`](spreadsheet/).
- **Skrip Generator:** [`scripts/build_semua_subproyek.py`](scripts/build_semua_subproyek.py).
- **Skrip Audit Independen:** [`scripts/verify_semua_subproyek.py`](scripts/verify_semua_subproyek.py).
- *(Arsip)* Versi pilot awal `PRE-02_Simulasi_Utama.xlsx` disimpan di `spreadsheet/arsip_lama/PRE-02_Simulasi_Utama_v1_P01_lama.xlsx`.

---

## 2. Hasil Simulasi *Baseline* (`S0` — 8 Subproyek, 100 Iterasi)

Kondisi *Baseline*: kapasitas resource normal PMP, peluang CR `10%`, faktor mitigasi risiko `f = 0,40`. Ambang terlambat utama: **`> 5% T`**. Seluruh modus (`B22` dan `M27`) menggunakan lebar kelas & grid identik (`8/8 MATCH`).

| Subproyek | Modul | Akt | Risiko | Baseline $T$ | Tepat Waktu | Terlambat $>5\% T$ | Eskalasi $>10\% T$ | Avg Selesai | Avg Telat | Min – Maks | Modus |
| :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **`P-FNE-01`** | Foundation & Core Platform | 40 | 17 | 131 | 61,0% | **39,0%** | 5,0% | 137,58 | +6,58 | 132,58 – 149,81 | 135–139 h (58%) |
| **`P-FNE-02`** | Core Agricultural Operations | 153 | 9 | 232 | 99,0% | **1,0%** | 0,0% | 238,05 | +6,05 | 234,50 – 244,92 | 235–238 h (51%) |
| **`P-FNE-03`** | Supply Chain & Procurement | 16 | 22 | 220 | 39,0% | **61,0%** | 7,0% | 232,92 | +12,92 | 223,00 – 250,01 | 226–232 h (41%) |
| **`P-FNE-04`** | Production & Manufacturing | 6 | 18 | 120 | 2,0% | **98,0%** | 84,0% | 137,09 | +17,09 | 124,50 – 155,30 | 132–138 h (47%) |
| **`P-FNE-05`** | Commerce, Sales & Logistics | 14 | 29 | 123 | 52,0% | **48,0%** | 3,0% | 129,53 | +6,53 | 125,19 – 140,35 | 126–129 h (46%) |
| **`P-FNE-06`** | Finance & HCM | 12 | 13 | 120 | 53,0% | **47,0%** | 8,0% | 126,33 | +6,33 | 121,17 – 137,19 | 123–126 h (42%) |
| **`P-FNE-07`** | Intelligence & Decision Platform | 77 | 12 | 128 | 85,0% | **15,0%** | 0,0% | 132,51 | +4,51 | 129,28 – 139,98 | 131–134 h (59%) |
| **`P-FNE-08`** | Advanced & Autonomous Enterprise | 19 | 28 | 62 | 42,0% | **58,0%** | 3,0% | 65,41 | +3,41 | 62,84 – 71,13 | 64–66 h (62%) |
| **Total / Rata-rata** | **8 Subproyek** | **337** | **148** | **142,0** | **54,1%** | **45,9%** | **13,8%** | **149,93** | **+7,93** | — | — |

---

## 3. Pengaruh Variasi Jumlah Sumber Daya (`1, 2, 3` Orang / Tim)

| Subproyek | Variasi Peran Kunci | 1 Orang / Tim | 2 Orang / Tim | 3 Orang / Tim (`S0`/Max) | Pola / Temuan |
| :--- | :--- | :---: | :---: | :---: | :--- |
| **`P-FNE-01`** | DevOps | **100,0%** (136 h) | **39,0%** (131 h) | **39,0%** (131 h) | Titik jenuh tercapai di **2 orang DevOps**. |
| **`P-FNE-01`** | Backend | **100,0%** (171 h) | **48,0%** (131 h) | **39,0%** (131 h) | Menurun bertahap dari 100% $\rightarrow$ 48% $\rightarrow$ 39%. |
| **`P-FNE-02`** | Backend *(4 org base)* | **100,0%** (316 h) | **10,0%** (235 h) | **1,0%** (232 h) | Bottleneck ekstrem di Backend=1 (+91,73 h). `QA=1` = **100,0%** (259 h). |
| **`P-FNE-03`** | Tim Scrum | **61,0%** (220 h, `S0`) | **0,0%** (160 h) | **0,0%** (150 h) | Paralelisasi 2 tim memangkas keterlambatan ke **0%** (lebih cepat 50,90 h vs $T$). |
| **`P-FNE-04`** | Tim Scrum | **98,0%** (120 h) | **98,0%** (120 h) | **98,0%** (120 h) | Rantai dependensi sekuensial — tambah tim tidak membantu. |
| **`P-FNE-05`** | Tim Scrum | **48,0%** (123 h) | **48,0%** (123 h) | **48,0%** (123 h) | Rantai dependensi sekuensial — fokus ke risiko & CR. |
| **`P-FNE-06`** | Tim Inti | **47,0%** (120 h) | **47,0%** (120 h) | **47,0%** (120 h) | Rantai dependensi sekuensial — fokus ke risiko & CR. |
| **`P-FNE-07`** | Backend | **100,0%** (190 h) | **100,0%** (140 h) | **15,0%** (128 h) | Sangat sensitif: baru turun tajam saat Backend = **3 orang**. |
| **`P-FNE-07`** | Data Engineer | **100,0%** (153 h) | **53,0%** (130 h) | **15,0%** (128 h) | Turun bertahap 100% $\rightarrow$ 53% $\rightarrow$ 15%. |
| **`P-FNE-08`** | Pool Teknis (IoT/Twin/Auto) | **58,0%** (62 h) | **58,0%** (62 h) | **58,0%** (62 h) | Dependensi fase berurutan membatasi manfaat penambahan pool. |

---

## 4. Pengaruh Rentang Acak *Change Request* (CR) & Mitigasi Risiko (`f`)

| Subproyek | CR `0%–5%` | `S0` (CR `10%`, `f=0,40`) | CR `20%–25%` | $\Delta$CR | Mitigasi `10%–20%` | Minim Mitigasi `80%–100%` | $\Delta$Risiko |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **`P-FNE-01`** | 4,0% | 39,0% | 87,0% | **+83,0%** | 23,0% | 87,0% | **+64,0%** |
| **`P-FNE-02`** | 0,0% | 1,0% | 73,0% | **+73,0%** | 1,0% | 3,0% | **+2,0%** |
| **`P-FNE-03`** | 22,0% | 61,0% | 89,0% | **+67,0%** | 20,0% | 95,0% | **+75,0%** |
| **`P-FNE-04`** | 97,0% | 98,0% | 99,0% | **+2,0%** | 60,0% | 100,0% | **+40,0%** |
| **`P-FNE-05`** | 16,0% | 48,0% | 89,0% | **+73,0%** | 15,0% | 98,0% | **+83,0%** |
| **`P-FNE-06`** | 14,0% | 47,0% | 72,0% | **+58,0%** | 21,0% | 86,0% | **+65,0%** |
| **`P-FNE-07`** | 3,0% | 15,0% | 85,0% | **+82,0%** | 6,0% | 58,0% | **+52,0%** |
| **`P-FNE-08`** | 21,0% | 58,0% | 89,0% | **+68,0%** | 19,0% | 97,0% | **+78,0%** |
| **Rata-rata 8 Subproyek** | **22,1%** | **45,9%** | **85,4%** | **+63,3%** | **20,6%** | **78,0%** | **+57,4%** |

---

## 5. Validasi & Kalibrasi Akurasi (Audit Independen `verify_semua_subproyek.py`)

Seluruh **9 spreadsheet aktif** (`PRE-02_Simulasi_P01..08.xlsx` + `PRE-02_Rekap_8_Subproyek.xlsx`) telah diperbaiki dan diverifikasi secara independen langsung dari XML `<f>` dan `<v>`:

- **Total formula diaudit:** **`759.291` formula** (`0` error, `0` `_xlfn.`, `0` tanda kurung tak seimbang, `0` cache `<v>` hilang, `fullCalcOnLoad="1"` aktif, `Parameter_Skenario!C6 = 1` mode beku).
- **Keselarasan jadwal deterministik vs PMP/`v2`:** **`0` perbedaan dari `337` aktivitas** (penjadwalan *earliest-start discrete-event FCFS* memperbaiki `P-FNE-07` dari `131` menjadi **`128` hari** sesuai resmi PMP-07/`v2`).
- **Pemetaan 148 risiko berbasis domain 1-ke-1:** menggantikan pemetaan modulo awal pada `P02..P08` sehingga setiap risiko menempel pada aktivitas kritis yang relevan (menghilangkan artefak `ΔRisiko = 0,0%` pada `P-FNE-02` dan menyelaraskan `P-FNE-04` serta `P-FNE-07`).
- **Konsistensi modus & validasi otomatis:** **`8/8` subproyek `B22 == M27`** (grid & lebar kelas seragam) dan **`48/48` cek otomatis `LULUS`**.
- **Paritas lintas workbook:** **`0` perbedaan** antara `PRE-02_Rekap_8_Subproyek.xlsx` (seluruh 66 baris `Matriks_Lengkap`, `Rekap_Baseline`, `Pengaruh_Resource`, dan `Pengaruh_CR_dan_Risiko`) dengan kedelapan berkas `P01..P08`.

Perbandingan *Baseline* `S0` (100 iterasi) terhadap benchmark `PRE-02_sesuai_paper.xlsx` (1.000 iterasi):

| Subproyek | $T$ (hari) | `S0` $P(>5\%T)$ | Paper $P(>5\%T)$ | $\Delta P$ | `S0` Avg Telat | Paper Avg Telat | $\Delta$Telat |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **`P-FNE-01`** | 131 | 39,0% | 40,3% | −1,3% | 6,58 h | 6,16 h | +0,42 h |
| **`P-FNE-02`** | 232 | 1,0% | 0,4% | +0,6% | 6,05 h | 5,89 h | +0,16 h |
| **`P-FNE-03`** | 220 | 61,0% | 57,6% | +3,4% | 12,92 h | 12,85 h | +0,06 h |
| **`P-FNE-04`** | 120 | 98,0% | 98,9% | −0,9% | 17,09 h | 18,61 h | −1,51 h |
| **`P-FNE-05`** | 123 | 48,0% | 55,7% | −7,7% | 6,53 h | 6,91 h | −0,38 h |
| **`P-FNE-06`** | 120 | 47,0% | 38,1% | +8,9% | 6,33 h | 5,85 h | +0,48 h |
| **`P-FNE-07`** | 128 | 15,0% | 13,2% | +1,8% | 4,51 h | 3,85 h | +0,66 h |
| **`P-FNE-08`** | 62 | 58,0% | 54,0% | +4,0% | 3,41 h | 3,41 h | +0,00 h |

*(Seluruh deviasi $\Delta P$ berada dalam rentang sampling normal 100 iterasi, `SE ≈ ±5%`.)*

---

## 6. Profil & Karakteristik Masing-Masing Subproyek (`P-FNE-01` s.d. `P-FNE-08`)

> Tersedia pula sebagai lembar khusus **`Profil_8_Subproyek`** di [`spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx`](spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx) lengkap dengan rumus hidup lintas-sheet dan pengelompokan arsitektur.

| Subproyek | Fokus Fungsi & Teknologi Utama | Komposisi Tim / Peran Kunci | Struktur Jadwal | Rk/Akt | Profil Dominan & Poin Penjelasan |
| :--- | :--- | :--- | :--- | :---: | :--- |
| **`P-FNE-01`** | Pondasi Tier-0: IAM (Keycloak), Kong Gateway, Kafka, Kubernetes, Audit Trail | 16 org (`DevOps 3`, `Backend 5`, `Frontend 3`, `Security 2`, `QA 2`, `PM 1`) | Paralel multi-role | 0,43 | *CR-driven* (`+83,0%`) & resource non-linear: `DevOps` jenuh di 2 org (`100%→39%→39%`), `Backend` turun `100%→48%→39%`. |
| **`P-FNE-02`** | Operasional pertanian/peternakan: GIS/lahan, siklus tanam, panen, ternak, *mobile offline-first* (Flutter) | 15 org (`Backend 4`, `Frontend 2`, `QA 2`, `Mobile 1`, PM/PO/Lead/BA) | Paralel sangat granular | 0,06 | Paling aman di `S0` (`1,0%`, `T=232 h`), tapi *bottleneck* parah di `Backend=1` & `QA=1` (`100%`) dan rentan CR (`+73,0%`). |
| **`P-FNE-03`** | Rantai pasok & pengadaan: supplier, PO, inventori, multi-gudang, QC, *traceability* batch/lot | 1 Tim Scrum (cabang sprint dapat diparalelkan) | Paralelisasi sprint | 1,38 | Satu-satunya proyek yang turun ke **`0%`** bila tim ditambah (`2 tim → 160 h`, `3 tim → 150 h` vs `T=220 h`). |
| **`P-FNE-04`** | Produksi & manufaktur: MRP Engine, BOM multi-level, eksekusi produksi, *costing*, aset, SCADA/OPC-UA | 1 Tim Scrum (`M2–M7` berurutan) | Sekuensial makro | 3,00 | Paling rawan terlambat (`S0=98,0%`, kepadatan tertinggi); tambah tim `0%` efek, mitigasi kuat pun `60,0%`. |
| **`P-FNE-05`** | Penjualan omnichannel, CRM, *marketplace*, logistik/*cold chain*, portal pelanggan | 1 Tim Scrum (14 sprint/milestone berantai) | Sekuensial sprint | 2,07 | Risiko terbanyak (`29` risiko); tambah tim `0%` efek, paling responsif terhadap mitigasi (`ΔRisiko=+83,0%`: `15%→98%`). |
| **`P-FNE-06`** | Keuangan korporat (GL, *auto-journal*, PSAK 69, *three-way matching*) & HCM/*payroll* | 2 Tim (`Tim Inti` jalur kritis + `Tim Frontend` di `M6`) | Jalur kritis sekuensial | 1,08 | Jalur kritis `Tim Inti` berurutan (tambah tim `0%` efek); sensitivitas seimbang antara risiko (`+65,0%`) & CR (`+58,0%`). |
| **`P-FNE-07`** | Analitik & keputusan: Data Lake/ClickHouse, ETL/CDC, Dashboard KPI, 5 Model AI/ML, Neo4j, *What-If* | 18 org (`Backend 3`, `Data Eng 3`, `DS`, `ML/KG Eng`, `FE`, `QA 2`, dll.) | Paralel multi-role | 0,16 | `S0` terkendali (`15,0%`), tapi rapuh jika `Backend<3` (`1` & `2` tetap `100%`); `Data Eng` `100%→53%→15%`; dominan CR (`+82,0%`). |
| **`P-FNE-08`** | Teknologi otonom: IoT (MQTT/LoRaWAN), *Digital Twin*, simulasi panen, *Rule Engine* (Drools) | 21 org (Pool `IoT/Twin/Auto @2`, Sim, Lead, FE, QA, BA, PM) | Jalur kritis sekuensial | 1,47 | Basis kalibrasi `f=0,40` (`PMP-08 §9.6.2`, `S0=+3,41 h ≈ +5,5% T`); 19 akt kritis berantai → tambah pool `0%` efek, fokus mitigasi (`+78,0%`). |

---

## 7. Bahan Poin Utama untuk Draf Paper (Bab Hasil & Pembahasan)

1. **Keterbatasan Sumber Daya Bersifat Non-Linear & Bergantung Struktur Dependensi:**
   - Pada subproyek paralel multi-role (`P-FNE-01`, `P-FNE-02`, `P-FNE-07`, dan `P-FNE-03`), pengurangan personel memicu lonjakan probabilitas keterlambatan ekstrem hingga **100%**, namun penambahan melampaui titik jenuh (misal `DevOps = 2` vs `3` pada `P-FNE-01`) tidak lagi menurunkan keterlambatan.
   - Pada subproyek berantai sekuensial (`P-FNE-04`, `P-FNE-05`, `P-FNE-06`, `P-FNE-08`), penambahan kapasitas paralel saja **tidak cukup** memangkas keterlambatan tanpa restrukturisasi dependensi.
2. **Dua Profil Sensitivitas Dominan:**
   - **Proyek *CR-Driven*** (`P-FNE-02`, `P-FNE-07`, `P-FNE-01`): aktivitas banyak dengan rasio risiko per aktivitas rendah (`P-FNE-02`: hanya 9 risiko pada 153 aktivitas durasi pendek, sehingga $\Delta$Risiko = `+2,0%`) $\rightarrow$ pengendalian *Change Control* memberi dampak paling besar ($\Delta$CR hingga **`+83,0%`**).
   - **Proyek *Risk-Driven*** (`P-FNE-04`, `P-FNE-05`, `P-FNE-08`): rasio risiko per aktivitas tinggi (18 risiko pada 6 aktivitas di `P-FNE-04` menyebabkan mitigasi kuat sekalipun masih menyisakan `60,0%` keterlambatan) $\rightarrow$ mitigasi risiko wajib menjadi prioritas utama ($\Delta$Risiko hingga **`+83,0%`**).
3. **Implikasi Praktis:** *Project Manager* tidak cukup menerapkan satu resep seragam; proyek berantai padat risiko membutuhkan investasi mitigasi aktif dan *re-baselining*/restrukturisasi jadwal, sementara proyek paralel padat aktivitas membutuhkan alokasi personel tepat di titik *bottleneck* (`Backend`, `QA`, `Data Engineer`) dan disiplin *Change Control*.
