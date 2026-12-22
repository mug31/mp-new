# Prediksi Probabilitas Keterlambatan Proyek Multi Sumber Daya Terbatas

**Mukti Baskara¹, Rafiq¹, Muhammad Nailul Ghufron Majid¹**

¹Program Studi Teknik Informatika, Fakultas Sains dan Teknologi, Universitas Islam Negeri Maulana Malik Ibrahim Malang  
*(Draf Lengkap untuk Bimbingan — 22 Desember 2026 | Target: Jurnal Pustaka Data, ID Naskah OJS 2680 | Catatan: lengkapi NIM, surel tiap penulis, dan konfirmasi pencantuman pembimbing Dr. Muhammad Ainul Yaqin, S.Si., M.Kom. sebelum pengiriman akhir)*

---

## Abstrak

Estimasi jadwal deterministik pada portofolio proyek teknologi informasi berskala besar kerap gagal menangkap ketidakpastian akibat keterbatasan sumber daya bersama, perubahan ruang lingkup (*change request*/CR), dan realisasi risiko. Penelitian ini memodelkan prediksi probabilitas keterlambatan proyek *multi sumber daya terbatas* pada delapan subproyek Super ERP Farm Nation Enterprise (`P-FNE-01` s.d. `P-FNE-08`, mencakup 337 aktivitas dan 148 risiko terdaftar) melalui simulasi *Monte Carlo* berbasis spreadsheet yang transparan dan dapat diaudit. Jadwal dasar ditentukan dengan algoritma *earliest-start discrete-event First-Come First-Served* (FCFS) dan cocok 100% tanpa selisih terhadap jadwal resmi dokumen PMP (`0/337` aktivitas). Seluruh skenario dijalankan sebanyak 100 iterasi (*100 universe*) menggunakan *Common Random Numbers* (CRN) pada empat kelompok perlakuan: kondisi *baseline* (`S0`), variasi bertingkat sumber daya (`1, 2, 3` orang/tim), rentang acak peluang CR (`0%–5%` vs `10%` vs `20%–25%`), dan rentang acak faktor mitigasi risiko (`f = 0,10–0,20` vs `0,40` vs `0,80–1,00`). Hasil *baseline* menunjukkan rentang probabilitas keterlambatan utama (`> 5% T`) sangat lebar, dari `1,0%` (`P-FNE-02`) hingga `98,0%` (`P-FNE-04`), dengan rata-rata `45,9%` dan rata-rata keterlambatan `+7,93` hari kerja. Variasi sumber daya menampakkan pola non-linear: `DevOps` pada `P-FNE-01` jenuh di 2 orang (`100,0% → 39,0% → 39,0%`), `Backend` pada `P-FNE-07` masih `100,0%` terlambat pada 2 orang sebelum turun ke `15,0%` pada 3 orang, paralelisasi 2 Tim Scrum pada `P-FNE-03` memangkas keterlambatan dari `61,0%` ke `0,0%`, sementara proyek berantai sekuensial (`P-FNE-04, 05, 06, 08`) tidak terbantu oleh penambahan tim (`0%` efek). Rata-rata delapan subproyek mencatat kenaikan keterlambatan `ΔCR = +63,3%` dan `ΔRisiko = +57,4%`. Audit independen memastikan `0` kesalahan pada `759.291` formula aktif, `48/48` cek otomatis berstatus `LULUS`, serta kesesuaian statistik terhadap benchmark `1.000` iterasi. Temuan ini menghasilkan tipologi manajerial dua klaster untuk memprioritaskan alokasi kapasitas peran kritis, disiplin *change control*, dan mitigasi risiko aktif.

**Kata kunci:** probabilitas keterlambatan, simulasi *Monte Carlo*, *multi sumber daya terbatas*, *change request*, manajemen risiko, spreadsheet.

## Abstract

Deterministic scheduling estimates in large-scale enterprise IT portfolios often fail to quantify schedule uncertainty driven by shared resource constraints, change requests (CR), and realized risks. This study models delay probability prediction for multi-resource-constrained projects across eight subprojects of the Farm Nation Enterprise Super ERP (`P-FNE-01` through `P-FNE-08`, totaling 337 activities and 148 registered risks) using a transparent, auditable spreadsheet-based Monte Carlo simulation. Baseline schedules are constructed via an earliest-start discrete-event First-Come First-Served (FCFS) algorithm matching official PMP baseline schedules with zero discrepancies (`0/337` activities). Each scenario executes 100 iterations under Common Random Numbers (CRN) across four experimental groups: normal baseline (`S0`), tiered resource capacities (`1, 2, 3` staff or teams), stochastic CR probability ranges (`0%–5%` vs `10%` vs `20%–25%`), and stochastic risk mitigation factor ranges (`f = 0.10–0.20` vs `0.40` vs `0.80–1.00`). Baseline delay probabilities (`> 5% T`) span from `1.0%` (`P-FNE-02`) to `98.0%` (`P-FNE-04`), averaging `45.9%` (`+7.93` working days). Resource variations exhibit pronounced non-linearity: `DevOps` in `P-FNE-01` saturates at two engineers (`100.0% → 39.0% → 39.0%`), `Backend` in `P-FNE-07` remains `100.0%` delayed with two engineers before dropping to `15.0%` at three, parallelizing two Scrum teams in `P-FNE-03` eliminates delays from `61.0%` to `0.0%`, whereas strictly sequential chains (`P-FNE-04, 05, 06, 08`) show zero gain from added capacity. On average across all eight subprojects, CR variation shifts delay probability by `+63.3%` and risk mitigation variation by `+57.4%`. Independent auditing verifies zero errors across `759,291` live formulas, `48/48` automated validation checks passed, and statistical consistency against a 1,000-iteration benchmark. The resulting two-cluster typology guides project managers in targeting bottleneck capacity, change control, and active risk mitigation according to dependency structure.

**Keywords:** delay probability, Monte Carlo simulation, resource-constrained project scheduling, change request, risk mitigation, spreadsheet modeling.

---

## 1. Pendahuluan

Pengembangan sistem *enterprise* berskala besar umumnya dipecah menjadi sejumlah subproyek yang saling bergantung dan berbagi tenaga kerja terbatas—suatu persoalan klasik yang dikenal sebagai *Resource-Constrained Multi-Project Scheduling Problem* (RCMPSP) (Browning & Yassine, 2010). Pada portofolio **Super ERP Farm Nation Enterprise (FNE)**, delapan subproyek (`P-FNE-01` s.d. `P-FNE-08`) mencakup fondasi infrastruktur *microservices*, operasional pertanian dan peternakan, rantai pasok, manufaktur, perdagangan dan logistik, keuangan dan SDM, platform analitik kecerdasan buatan, hingga otomasi berbasis IoT dan *Digital Twin*. Dalam kondisi semacam ini, kemacetan pada satu peran spesialis atau kemunculan perubahan ruang lingkup (*change request*/CR) serta risiko teknis dapat memicu efek domino (*cascading delay*) pada keseluruhan jadwal.

Secara tradisional, pengendalian jadwal proyek bertumpu pada pendekatan deterministik seperti *Critical Path Method* (CPM) dan *Earned Value Management* (EVM) beserta ekstensinya (*Earned Schedule* dan *Earned Duration*) (PMI, 2017; Larson & Gray, 2021; Batselier & Vanhoucke, 2015). Meskipun efektif untuk menetapkan patokan jadwal rencana (*baseline* `T`), estimasi deterministik hanya menghasilkan satu angka tunggal tanpa informasi seberapa besar peluang proyek meleset dari target atau seberapa parah ekor keterlambatannya. Sejumlah studi terdahulu mulai memanfaatkan *machine learning* untuk memprediksi keterlambatan proyek, misalnya peramalan durasi berbasis fitur EVM dan topologi jaringan (Wauters & Vanhoucke, 2016), klasifikasi keterlambatan *issue* perangkat lunak berbasis tautan dependensi (Choetkiertikul et al., 2017), serta prediksi kelas risiko keterlambatan menggunakan *decision tree* dan *naive Bayes* (Gondia et al., 2020). Di sisi lain, kajian simulasi RCMPSP mengevaluasi aturan prioritas heuristik terhadap keterlambatan portofolio (Browning & Yassine, 2010).

Namun demikian, terdapat tiga celah praktis dan metodologis yang belum sepenuhnya dijembatani. Pertama, banyak model klasifikasi hanya menghasilkan label diskret (*terlambat / tidak*, atau *rendah / sedang / tinggi*) sehingga manajer proyek kehilangan informasi probabilitas kontinu beserta rentang hari penyelesaian dan modus distribusi. Kedua, penelitian umumnya mengevaluasi satu proyek tunggal atau menyatukan metrik secara agregat tanpa membandingkan secara terkontrol pengaruh variabel bebas (`X`)—yakni kapasitas sumber daya bertingkat, ketidakpastian peluang CR, dan efektivitas mitigasi risiko—terhadap variabel terikat (`Y`) lintas arsitektur jadwal paralel maupun sekuensial. Ketiga, alat bantu *black-box* sulit diaudit langsung oleh praktisi manajemen proyek dalam sesi perencanaan dan evaluasi rutin.

Untuk menjawab celah tersebut, penelitian ini membangun kerangka **simulasi *Monte Carlo* berbasis spreadsheet dengan rumus hidup** pada seluruh delapan subproyek Super ERP FNE. Secara khusus, penelitian ini bertujuan untuk: (1) mengestimasi probabilitas keterlambatan, keparahan telat, rentang min–maks, dan modus penyelesaian pada kondisi *baseline* (`S0`) masing-masing subproyek; (2) mengkuantifikasi pengaruh kausal (`X → Y`) variasi bertingkat sumber daya (`1, 2, 3` orang/tim), rentang acak peluang CR, dan rentang acak faktor mitigasi risiko dengan rancangan *Common Random Numbers* (CRN); serta (3) merumuskan tipologi sensitivitas dan prioritas intervensi manajerial berdasarkan perbedaan struktur dependensi proyek. Kontribusi utama penelitian ini adalah penyediaan instrumen eksperimen probabilistik yang sepenuhnya transparan, dapat direproduksi, telah diaudit secara independen pada tingkat formula, dan langsung dapat dioperasikan oleh *project manager* tanpa dependensi perangkat lunak khusus.

---

## 2. Metode Penelitian

### 2.1 Sumber Data dan Profil Delapan Subproyek

Data primer diekstraksi dari delapan dokumen resmi *Project Management Plan* (PMP-01 s.d. PMP-08) portofolio Super ERP Farm Nation Enterprise. Seluruh elemen input mencakup daftar aktivitas, durasi rencana (`d`), relasi *predecessor*, kebutuhan personel multi-peran per aktivitas, ketersediaan sumber daya beserta tanggal bergabung (*start/end day*), dan *risk register* lengkap beserta peluang serta level dampaknya. Ringkasan karakteristik struktural kedelapan subproyek disajikan pada **Tabel 1**.

| Subproyek | Nama Modul | Akt | Risiko | Rasio Rk/Akt | Baseline T (hari) | Komposisi Tim / Peran Kunci | Struktur Jadwal |
| :--- | :--- | :---: | :---: | :---: | :---: | :--- | :--- |
| **`P-FNE-01`** | Foundation & Core Platform | 40 | 17 | 0,43 | 131 | 16 org (DevOps 3, Backend 5, Frontend 3, Security 2, QA 2, PM 1) | Paralel multi-role |
| **`P-FNE-02`** | Core Agricultural Operations | 153 | 9 | 0,06 | 232 | 15 org (Backend 4, Frontend 2, QA 2, Mobile 1, PM, PO, Lead, BA) | Paralel sangat granular |
| **`P-FNE-03`** | Supply Chain & Procurement | 16 | 22 | 1,38 | 220 | 1 Tim Scrum (cabang sprint dapat diparalelkan) | Paralelisasi sprint |
| **`P-FNE-04`** | Production & Manufacturing | 6 | 18 | 3,00 | 120 | 1 Tim Scrum (milestone M2–M7 berurutan) | Sekuensial makro |
| **`P-FNE-05`** | Commerce, Sales & Logistics | 14 | 29 | 2,07 | 123 | 1 Tim Scrum (14 sprint/milestone berantai) | Sekuensial sprint |
| **`P-FNE-06`** | Enterprise Finance & HCM | 12 | 13 | 1,08 | 120 | 2 Tim (1 Tim Inti jalur kritis + 1 Tim Frontend di M6) | Jalur kritis sekuensial |
| **`P-FNE-07`** | Intelligence & Decision Platform | 77 | 12 | 0,16 | 128 | 18 org (Backend 3, Data Eng 3, DS, ML/KG Eng, FE, QA 2, dll.) | Paralel multi-role |
| **`P-FNE-08`** | Advanced & Autonomous Enterprise | 19 | 28 | 1,47 | 62 | 21 org (Pool IoT/Twin/Auto @2, Sim, Lead, FE, QA, BA, PM) | Jalur kritis sekuensial |
| **Total / Rata-rata** | **8 Subproyek** | **337** | **148** | **0,44** | **142,0** | — | — |

Kedelapan subproyek mewakili spektrum arsitektur yang kontras: dari proyek sangat granular beraktivitas pendek 1–5 hari dengan rasio risiko sangat rendah (`P-FNE-02`: 153 aktivitas, `Rk/Akt = 0,06`), hingga proyek makro berantai sekuensial dengan kepadatan risiko ekstrem (`P-FNE-04`: 6 milestone, `Rk/Akt = 3,00`). Khusus pada `P-FNE-08`, aktivitas diekstraksi dari jalur kritis resmi `PMP-08 §4.10.2` sehingga sekaligus berfungsi sebagai referensi kalibrasi faktor mitigasi risiko.

### 2.2 Penjadwalan Baseline (Earliest-Start Discrete-Event FCFS)

Sebelum simulasi acak dijalankan, jadwal deterministik *baseline* (`T`) dan jadwal tiap skenario sumber daya dibangkitkan menggunakan algoritma *earliest-start discrete-event First-Come First-Served* (FCFS) multi-role. Pada setiap langkah penjadwalan, himpunan aktivitas yang seluruh *predecessor*-nya telah selesai diurutkan menurut kunci tiga tingkat: `(st_j, rd_j, idx_j)`, di mana `st_j` adalah hari mulai paling awal setelah ketersediaan seluruh peran yang diminta terpenuhi, `rd_j` adalah hari kesiapan logis dari *predecessor*, dan `idx_j` adalah urutan aktivitas asli sebagai pemutus seri.

Aturan *earliest-start* ini sangat krusial pada proyek multi-role bercabang seperti `P-FNE-07` (`77` aktivitas, `27` aktivitas multi-peran), karena mencegah anomali pengurutan string kode WBS (misalnya `"3.11"` mendahului `"3.2"`). Apabila kapasitas suatu peran `k_r` pada skenario pembatasan lebih kecil daripada jumlah yang diminta aktivitas `n_{j,r}` (misalnya pembatasan `Backend = 1` pada tugas yang membutuhkan `Backend:2`), maka seluruh personel tersedia dialokasikan dan durasi dasar aktivitas diskalakan secara proporsional dengan faktor `m_j = max_r(n_{j,r} / k_r)`. Ketergantungan antrean personel disisipkan secara eksplisit sebagai *wait-edge* pada rumus `MAX(...)` di dalam spreadsheet sehingga dampak penundaan satu tugas otomatis merambat ke tugas berikutnya yang menunggu petugas yang sama.

### 2.3 Formulasi Model Simulasi Monte Carlo

Simulasi dijalankan di dalam sembilan workbook Excel portabel (`PRE-02_Simulasi_P01.xlsx` s.d. `PRE-02_Simulasi_P08.xlsx` dan `PRE-02_Rekap_8_Subproyek.xlsx`) menggunakan rumus standar tanpa fungsi khusus (`0` token `_xlfn.`). Pada setiap iterasi (*universe*) `i ∈ {1, ..., 100}`, durasi stokastik aktivitas `j` dirumuskan sebagai berikut:

$$D_{i,j} = \text{round}\!\left(d_j \cdot m_j \cdot (1 + c_{i,j}) + \sum_{r \in R(j)} \mathbb{I}\!\left(u^{(\text{rk})}_{i,r} < p_r\right)\, d_j\, s_r\, f_i,\; 4\right)$$

dengan `d_j` durasi rencana aktivitas `j` (hari kerja), `m_j` faktor penskalaan kapasitas, `c_{i,j}` tambahan proporsional akibat *Change Request* (CR), `R(j)` himpunan risiko terdaftar yang dipetakan ke aktivitas `j`, `p_r` peluang kemunculan risiko dari *risk register* PMP, `s_r` skala dampak jadwal risiko, dan `f_i` faktor mitigasi risiko efektif pada iterasi `i`.

Pemodelan komponen ketidakpastian ditetapkan sebagai berikut:
1. **Peluang dan kelas kesulitan CR:** Mengikuti revisi arahan pembimbing, peluang CR per iterasi ditarik secara acak seragam dari rentang `[p_min, p_max]`, yakni `p_CR,i = round(p_min + u_i^(pCR) × (p_max − p_min), 4)`. Jika undian `u_{i,j}^(CR) < p_CR,i`, maka terjadi CR dengan tiga kelas kesulitan: *rendah* (`60%`, tambahan acak `10%–20%`), *sedang* (`30%`, tambahan `30%`), dan *tinggi* (`10%`, tambahan `50%`).
2. **Skala dampak, pemetaan risiko, dan faktor mitigasi:** Skala dampak jadwal 5 tingkat mengacu pada `PMP-01 §9.3.1 Probability-Impact Matrix`: Level 1 (`0,5%`), Level 2 (`3,0%`), Level 3 (`7,5%`), Level 4 (`15,0%`), dan Level 5 (`25,0%`). Seluruh **148 risiko** dipetakan secara 1-ke-1 berbasis domain ke aktivitas kritis yang relevan (menghindari penumpukan semu pada aktivitas inisiasi awal). Faktor mitigasi risiko pada iterasi `i` ditarik acak seragam dari rentang `[f_min, f_max]`, yakni `f_i = round(f_min + u_i^(f) × (f_max − f_min), 4)`. Nilai *baseline* `f = 0,40` dikalibrasi terhadap target analisis risiko kuantitatif `PMP-08 §9.6.2` (target 20 minggu, median P50 = 21 minggu atau `+5%`).
3. **Ambang keterlambatan:** Mengacu pada aturan *change control* `PMP-01`, ambang terlambat utama ditetapkan sebesar **`> 5% T`** (perubahan yang membutuhkan persetujuan Sponsor), sedangkan ambang eskalasi ditetapkan sebesar **`> 10% T`**.
4. **Common Random Numbers (CRN) dan reproduksibilitas:** Seluruh skenario dalam satu subproyek berbagi matriks 100 baris bilangan acak yang sama pada sheet `Bilangan_Acak` agar selisih antar-skenario murni mencerminkan pengaruh perlakuan `X`, bukan derau sampling (Law, 2015). Saklar `Parameter_Skenario!C6` memungkinkan pergantian instan antara mode beku (`1`, hasil stabil untuk pelaporan) dan mode `RAND()` hidup (`0`, simulasi acak ulang langsung).

### 2.4 Desain Eksperimen (Pola Kausal X → Y)

Rancangan eksperimen memperluas skenario tunggal menjadi empat kelompok perlakuan sistematis di seluruh delapan subproyek (**66 baris konfigurasi** total: 62 skenario simulasi unik ditambah 4 baris rujukan kapasitas penuh yang identik dengan `S0` untuk kelengkapan kurva `1–2–3` orang):
- **Kelompok 0 — *Baseline* (`S0`):** kapasitas normal sesuai PMP, peluang CR tetap `10%`, dan faktor mitigasi `f = 0,40`.
- **Kelompok 1 — Variasi sumber daya bertingkat (`1, 2, 3` orang/tim):** menguji `DevOps` dan `Backend` pada `P-FNE-01` (`1, 2, 3+`), `Backend` (`1, 2, 3`) dan `QA` (`1` vs `2`) pada `P-FNE-02`, jumlah `Tim Scrum`/`Tim Inti` (`1, 2, 3` tim) pada `P-FNE-03, 04, 05, 06`, `Backend` dan `Data Engineer` (`1, 2, 3`) pada `P-FNE-07`, serta `Pool Teknis` (`IoT/Twin/Auto = 1, 2, 3` org/pool) pada `P-FNE-08`.
- **Kelompok 2 — Rentang acak peluang CR:** membandingkan skenario **CR Rendah (`0%–5%`)** terhadap *baseline* (`10%`) dan **CR Tinggi (`20%–25%`)**.
- **Kelompok 3 — Rentang acak mitigasi risiko:** membandingkan skenario **Mitigasi Kuat (`f = 0,10–0,20`)** terhadap *baseline* (`0,40`) dan **Minim Mitigasi (`f = 0,80–1,00`)**.

### 2.5 Metrik Evaluasi dan Prosedur Verifikasi

Keluaran utama yang dilaporkan mencakup probabilitas keterlambatan utama `P(> 5% T)`, probabilitas eskalasi `P(> 10% T)`, galat baku binomial `SE = √(P(1 − P) / N)`, selisih pengaruh `ΔP = P_skenario − P_S0`, rata-rata dan median (P50) keterlambatan terhadap `T`, rentang minimum–maksimum hari selesai, serta rentang frekuensi tertinggi (**modus**) dengan lebar kelas dan grid yang diseragamkan antara histogram *baseline* (`B22`) dan tabel distribusi antar-skenario (`M27`).

Setiap workbook dilengkapi enam uji konsistensi otomatis berstatus `LULUS`/`GAGAL` (`48/48` uji total): kelengkapan tepat 100 iterasi di seluruh sheet, penjumlahan tepat waktu + terlambat = 100%, urutan `Min ≤ Rata-rata ≤ Maks`, ketidaksamaan `P(>10% T) ≤ P(>5% T)`, monotonisitas rentang CR, dan monotonisitas rentang mitigasi risiko. Selain itu, skrip audit independen (`verify_semua_subproyek.py`) mem-parsing langsung seluruh `759.291` formula dari XML berkas `.xlsx` untuk memverifikasi ketiadaan kesalahan sintaks, kelengkapan nilai *cache* `<v>`, paritas jadwal terhadap `v2`, konsistensi silang `PRE-02_Rekap_8_Subproyek.xlsx`, serta perbandingan statistik terhadap simulasi benchmark `1.000` iterasi (`PRE-02_sesuai_paper.xlsx`).

---

## 3. Hasil dan Pembahasan

### 3.1 Analisis Kondisi Baseline (`S0`) Delapan Subproyek

Hasil simulasi *baseline* (`S0`, 100 iterasi, CR `10%`, `f = 0,40`) pada seluruh delapan subproyek disajikan pada **Tabel 2** dan divisualisasikan pada **Gambar 1**.

| Subproyek | T (hari) | Ambang >5%T | Tepat Waktu | P(>5%T) | SE | P(>10%T) | Avg Selesai | Avg Telat | Med Telat | Min – Maks (h) | Modus |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :--- |
| **`P-FNE-01`** | 131 | 137,55 | 61,0% | **39,0%** | 4,9% | 5,0% | 137,58 | +6,58 | +5,86 | 132,58 – 149,81 | 135–139 h (58%) |
| **`P-FNE-02`** | 232 | 243,60 | 99,0% | **1,0%** | 1,0% | 0,0% | 238,05 | +6,05 | +5,83 | 234,50 – 244,92 | 235–238 h (51%) |
| **`P-FNE-03`** | 220 | 231,00 | 39,0% | **61,0%** | 4,9% | 7,0% | 232,92 | +12,92 | +12,14 | 223,00 – 250,01 | 226–232 h (41%) |
| **`P-FNE-04`** | 120 | 126,00 | 2,0% | **98,0%** | 1,4% | 84,0% | 137,09 | +17,09 | +16,61 | 124,50 – 155,30 | 132–138 h (47%) |
| **`P-FNE-05`** | 123 | 129,15 | 52,0% | **48,0%** | 5,0% | 3,0% | 129,53 | +6,53 | +6,02 | 125,19 – 140,35 | 126–129 h (46%) |
| **`P-FNE-06`** | 120 | 126,00 | 53,0% | **47,0%** | 5,0% | 8,0% | 126,33 | +6,33 | +5,69 | 121,17 – 137,19 | 123–126 h (42%) |
| **`P-FNE-07`** | 128 | 134,40 | 85,0% | **15,0%** | 3,6% | 0,0% | 132,51 | +4,51 | +4,20 | 129,28 – 139,98 | 131–134 h (59%) |
| **`P-FNE-08`** | 62 | 65,10 | 42,0% | **58,0%** | 4,9% | 3,0% | 65,41 | +3,41 | +3,35 | 62,84 – 71,13 | 64–66 h (62%) |
| **Rata-rata** | **142,0** | **149,10** | **54,1%** | **45,9%** | — | **13,8%** | **149,93** | **+7,93** | — | — | — |

![Gambar 1. Probabilitas keterlambatan utama (>5% T) dan eskalasi (>10% T) kondisi baseline (S0) pada 8 subproyek.](gambar/gambar1_baseline_8_subproyek.png)

Secara agregat, rata-rata probabilitas keterlambatan `> 5% T` pada kondisi normal sudah mencapai **`45,9%`**, sedangkan peluang eskalasi ke Sponsor (`> 10% T`) mencapai **`13,8%`**. Namun disparitas antar-subproyek sangat tajam. **`P-FNE-02`** tampil paling stabil (`P(>5%T) = 1,0%`, `P(>10%T) = 0,0%`) karena dua faktor struktural: ambang toleransi `5% T` relatif lebar (`11,60` hari dari `T = 232` hari), dan jumlah risiko terdaftarnya paling sedikit relatif terhadap jumlah aktivitas (`9` risiko pada `153` aktivitas berdurasi pendek 1–5 hari, rasio `0,06`). Sebaliknya, **`P-FNE-04`** berada pada zona bahaya ekstrem dengan `P(>5%T) = 98,0%` dan eskalasi `84,0%` (rata-rata telat `+17,09` hari, maksimum `155,30` hari), dipicu oleh konsentrasi `18` risiko pada hanya `6` milestone makro berantai (`3,00` risiko/aktivitas). Temuan ini mempertegas bahwa angka rata-rata portofolio menyembunyikan risiko ekstrem yang terkonsentrasi pada subproyek dengan kepadatan risiko tinggi dan struktur jadwal kaku.

### 3.2 Pengaruh Variasi Bertingkat Sumber Daya (`1, 2, 3` Orang/Tim)

Hasil pengujian kapasitas sumber daya bertingkat pada seluruh delapan subproyek (dengan CR `10%` dan `f = 0,40`) dirangkum pada **Tabel 3** dan divisualisasikan pada **Gambar 2**.

| Subproyek | Variasi Peran / Tim | Kode | Determ. (h) | Tepat Waktu | P(>5%T) | ΔP vs S0 | P(>10%T) | Avg Selesai | Avg Telat |
| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **`P-FNE-01`** | Baseline (Normal: DO=3, BE=5) | `S0` | 131 | 61,0% | 39,0% | 0,0% | 5,0% | 137,58 | +6,58 |
| **`P-FNE-01`** | DevOps = 1 orang | `R1_DevOps1` | 136 | 0,0% | **100,0%** | +61,0% | 25,0% | 142,61 | +11,61 |
| **`P-FNE-01`** | DevOps = 2 orang | `R1_DevOps2` | 131 | 61,0% | 39,0% | 0,0% | 5,0% | 137,58 | +6,58 |
| **`P-FNE-01`** | DevOps = 3 orang (= S0) | `R1_DevOps3` | 131 | 61,0% | 39,0% | 0,0% | 5,0% | 137,58 | +6,58 |
| **`P-FNE-01`** | Backend = 1 orang | `R2_Backend1` | 171 | 0,0% | **100,0%** | +61,0% | 100,0% | 178,60 | +47,60 |
| **`P-FNE-01`** | Backend = 2 orang | `R2_Backend2` | 131 | 52,0% | 48,0% | +9,0% | 6,0% | 138,14 | +7,14 |
| **`P-FNE-01`** | Backend = 3+ orang (= S0) | `R2_Backend3` | 131 | 61,0% | 39,0% | 0,0% | 5,0% | 137,58 | +6,58 |
| **`P-FNE-02`** | Baseline (Normal: BE=4, QA=2) | `S0` | 232 | 99,0% | 1,0% | 0,0% | 0,0% | 238,05 | +6,05 |
| **`P-FNE-02`** | Backend = 1 orang | `R1_Backend1` | 316 | 0,0% | **100,0%** | +99,0% | 100,0% | 323,73 | +91,73 |
| **`P-FNE-02`** | Backend = 2 orang | `R1_Backend2` | 235 | 90,0% | 10,0% | +9,0% | 0,0% | 241,21 | +9,21 |
| **`P-FNE-02`** | Backend = 3 orang | `R1_Backend3` | 232 | 99,0% | 1,0% | 0,0% | 0,0% | 238,05 | +6,05 |
| **`P-FNE-02`** | QA = 1 orang | `R2_QA1` | 259 | 0,0% | **100,0%** | +99,0% | 100,0% | 265,44 | +33,44 |
| **`P-FNE-03`** | Baseline (Tim Scrum = 1) | `S0` | 220 | 39,0% | 61,0% | 0,0% | 7,0% | 232,92 | +12,92 |
| **`P-FNE-03`** | Tim Scrum = 2 tim | `R1_Tim2` | 160 | 100,0% | **0,0%** | −61,0% | 0,0% | 169,10 | −50,90 |
| **`P-FNE-03`** | Tim Scrum = 3 tim | `R1_Tim3` | 150 | 100,0% | **0,0%** | −61,0% | 0,0% | 158,78 | −61,22 |
| **`P-FNE-04`** | Tim Scrum = 1 / 2 / 3 tim | `S0 / R1` | 120 | 2,0% | 98,0% | 0,0% | 84,0% | 137,09 | +17,09 |
| **`P-FNE-05`** | Tim Scrum = 1 / 2 / 3 tim | `S0 / R1` | 123 | 52,0% | 48,0% | 0,0% | 3,0% | 129,53 | +6,53 |
| **`P-FNE-06`** | Tim Inti = 1 / 2 / 3 tim | `S0 / R1` | 120 | 53,0% | 47,0% | 0,0% | 8,0% | 126,33 | +6,33 |
| **`P-FNE-07`** | Baseline (Normal: BE=3, DE=3) | `S0` | 128 | 85,0% | 15,0% | 0,0% | 0,0% | 132,51 | +4,51 |
| **`P-FNE-07`** | Backend = 1 orang | `R1_Backend1` | 190 | 0,0% | **100,0%** | +85,0% | 100,0% | 195,77 | +67,77 |
| **`P-FNE-07`** | Backend = 2 orang | `R1_Backend2` | 140 | 0,0% | **100,0%** | +85,0% | 100,0% | 144,87 | +16,87 |
| **`P-FNE-07`** | Data Engineer = 1 orang | `R2_DataEng1` | 153 | 0,0% | **100,0%** | +85,0% | 100,0% | 157,94 | +29,94 |
| **`P-FNE-07`** | Data Engineer = 2 orang | `R2_DataEng2` | 130 | 47,0% | 53,0% | +38,0% | 2,0% | 134,78 | +6,78 |
| **`P-FNE-07`** | Backend/DE = 3 orang (= S0) | `R1/R2_3` | 128 | 85,0% | 15,0% | 0,0% | 0,0% | 132,51 | +4,51 |
| **`P-FNE-08`** | Pool Teknis = 1 / 2 / 3 orang | `S0 / R1` | 62 | 42,0% | 58,0% | 0,0% | 3,0% | 65,41 | +3,41 |

![Gambar 2. Pengaruh variasi bertingkat sumber daya (1, 2, 3 orang/tim) terhadap probabilitas keterlambatan (>5% T).](gambar/gambar2_variasi_resource_123.png)

Tiga pola struktural muncul jelas dari eksperimen ini:
1. **Efek non-linear dan titik jenuh (*diminishing returns*):** Pada **`P-FNE-01`**, memangkas `DevOps` menjadi 1 orang melonjakkan keterlambatan ke `100,0%` (`+11,61 h`), tetapi menambah dari 2 menjadi 3 orang tidak lagi memberi manfaat (**titik jenuh tercapai di 2 orang**, `39,0%`). Pola berbeda tampak pada `Backend`: di `P-FNE-01` probabilitas turun bertahap `100,0% → 48,0% → 39,0%`, sedangkan di **`P-FNE-07`** keterlambatan tetap tertahan di **`100,0%`** pada 1 maupun 2 orang (`+67,77 h` dan `+16,87 h`) dan baru runtuh ke `15,0%` saat kapasitas mencapai 3 orang. Pada **`P-FNE-02`**, meskipun kondisi normalnya sangat aman (`1,0%`), pemangkasan `Backend = 1` memicu lonjakan terburuk di seluruh portofolio (`316` hari deterministik, rata-rata telat **`+91,73 h`**), dan `QA = 1` memicu `+33,44 h` (`100,0%` eskalasi).
2. **Keberhasilan paralelisasi pada struktur bercabang:** **`P-FNE-03`** menjadi satu-satunya subproyek yang berubah drastis lewat penambahan tim. Penggandaan dari 1 menjadi 2 Tim Scrum memotong jadwal deterministik dari `220` ke `160` hari dan menghapus seluruh risiko keterlambatan (`61,0% → 0,0%`, rata-rata selesai `50,90` hari lebih cepat dari patokan `T`). Penambahan tim ketiga hanya memangkas tambahan 10 hari (`150` hari, `−61,22 h`) dengan probabilitas tetap `0,0%`.
3. **Inelastisitas penuh pada rantai sekuensial:** Pada **`P-FNE-04`**, **`P-FNE-05`**, **`P-FNE-06`**, dan **`P-FNE-08`**, variasi kapasitas `1, 2, 3` orang/tim menghasilkan **`ΔP = 0,0%`** identik di seluruh metrik. Ketergantungan *finish-to-start* yang berantai linier membuat personel tambahan hanya menganggur tanpa dapat mempercepat jalur kritis.

### 3.3 Pengaruh Rentang Acak *Change Request* dan Mitigasi Risiko

Dampak pergeseran rentang acak peluang CR (`0%–5%` vs `10%` vs `20%–25%`) dan faktor mitigasi risiko `f` (`0,10–0,20` vs `0,40` vs `0,80–1,00`) terhadap `P(> 5% T)` dirangkum pada **Tabel 4**, serta ditampilkan pada **Gambar 3** dan **Gambar 4**.

| Subproyek | CR 0%–5% | S0 (CR 10%, f=0,40) | CR 20%–25% | ΔCR (Tinggi−Rendah) | Mitigasi 10%–20% | Minim Mitigasi 80%–100% | ΔRisiko (Minim−Kuat) |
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

![Gambar 3. Pengaruh rentang acak peluang Change Request (0%–5%, 10%, dan 20%–25%) terhadap P(>5% T).](gambar/gambar3_pengaruh_cr_8_subproyek.png)

![Gambar 4. Pengaruh rentang acak faktor mitigasi risiko f (0,10–0,20, 0,40, dan 0,80–1,00) terhadap P(>5% T).](gambar/gambar4_pengaruh_risiko_8_subproyek.png)

Secara rata-rata lintas portofolio, perubahan disiplin *change control* menggeser probabilitas keterlambatan sebesar **`+63,3%`** (`22,1% → 85,4%`), sedikit lebih besar daripada variasi efektivitas mitigasi risiko sebesar **`+57,4%`** (`20,6% → 78,0%`). Namun di tingkat individual terlihat dikotomi yang jelas:
- **Profil *CR-Driven* (`P-FNE-01`, `P-FNE-02`, `P-FNE-07`):** seluruhnya memiliki banyak aktivitas dengan rasio `Rk/Akt` rendah (`0,06–0,43`), sehingga perubahan ruang lingkup menyebar luas ke puluhan aktivitas. `P-FNE-02` menampilkan kontras paling tajam (`ΔCR = +73,0%` vs `ΔRisiko = +2,0%`), diikuti `P-FNE-07` (`+82,0%` vs `+52,0%`) dan `P-FNE-01` (`+83,0%` vs `+64,0%`).
- **Profil *Risk-Driven* (`P-FNE-04`, `P-FNE-05`, `P-FNE-08`, serta moderat pada `P-FNE-03` dan `P-FNE-06`):** kepadatan risiko tinggi (`1,08–3,00` risiko/aktivitas) menjadikan efektivitas mitigasi sebagai tuas paling menentukan. `P-FNE-05` mencatat **`ΔRisiko = +83,0%`** (`15,0% → 98,0%`), dan `P-FNE-08` mencapai **`+78,0%`** (`19,0% → 97,0%`). Kasus khusus terjadi pada **`P-FNE-04`**: nilai `ΔCR` hanya `+2,0%` bukan karena CR tidak berbahaya, melainkan karena *baseline*-nya sudah mengalami efek saturasi (`98,0%`); bahkan mitigasi kuat (`0,10–0,20`) pun hanya mampu menurunkan keterlambatan ke **`60,0%`**.

### 3.4 Validasi Model dan Kalibrasi Terhadap Benchmark 1.000 Iterasi

Seluruh sembilan berkas spreadsheet lolos audit independen (`verify_semua_subproyek.py`) tanpa satu pun kesalahan pada **`759.291` formula aktif**, `0/337` perbedaan jadwal deterministik terhadap `v2`, **`8/8` konsistensi modus** (`B22 == M27`), dan **`48/48` cek otomatis berstatus `LULUS`**. Sebagai uji stabilitas statistik dari `N = 100` iterasi, **Tabel 5** membandingkan *baseline* `S0` terhadap simulasi referensi `1.000` iterasi (`PRE-02_sesuai_paper.xlsx`).

| Subproyek | T (hari) | S0 P(>5%T) (100 iter) | Benchmark P(>5%T) (1.000 iter) | ΔP | S0 Avg Telat | Benchmark Avg Telat |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| **`P-FNE-01`** | 131 | 39,0% | 40,3% | −1,3% | 6,58 h | 6,16 h |
| **`P-FNE-02`** | 232 | 1,0% | 0,4% | +0,6% | 6,05 h | 5,89 h |
| **`P-FNE-03`** | 220 | 61,0% | 57,6% | +3,4% | 12,92 h | 12,85 h |
| **`P-FNE-04`** | 120 | 98,0% | 98,9% | −0,9% | 17,09 h | 18,61 h |
| **`P-FNE-05`** | 123 | 48,0% | 55,7% | −7,7% | 6,53 h | 6,91 h |
| **`P-FNE-06`** | 120 | 47,0% | 38,1% | +8,9% | 6,33 h | 5,85 h |
| **`P-FNE-07`** | 128 | 15,0% | 13,2% | +1,8% | 4,51 h | 3,85 h |
| **`P-FNE-08`** | 62 | 58,0% | 54,0% | +4,0% | 3,41 h | 3,41 h |

Seluruh selisih `ΔP` berada dalam rentang fluktuasi sampling normal `±2 SE` untuk `N = 100` iterasi (`SE` berkisar `1,0%–5,0%`). Lebih jauh, pada `P-FNE-08` sebagai subproyek kalibrasi `f = 0,40`, rata-rata keterlambatan simulasi (`3,41 h`) identik hingga dua desimal dengan benchmark `1.000` iterasi (`3,41 h`), dan mediannya (`+3,35 h = +5,40% T`) selaras erat dengan target `+5%` pada `PMP-08 §9.6.2`.

### 3.5 Sintesis Tipologi, Implikasi Manajerial, dan Keterbatasan

Temuan di atas menegaskan bahwa resep mitigasi seragam tidak efektif pada portofolio multiproyek yang heterogen. **Tabel 6** merangkum panduan praktis pengambilan keputusan berdasarkan dua klaster arsitektur yang teridentifikasi.

| Klaster Arsitektur | Subproyek | Ciri Utama & Sensitivitas | Prioritas Intervensi Manajer Proyek |
| :--- | :--- | :--- | :--- |
| **Paralel Multi-Role & *Resource-Sensitive*** | `P-FNE-01, 02, 03, 07` | Jalur paralel/bercabang; sensitivitas tinggi pada peran kunci hingga `100%` (atau turun ke `0%` di `P-FNE-03`); `ΔCR` dominan (`+67%` s.d. `+83%`). | Jaga kapasitas minimum peran *bottleneck* (`DevOps≥2`, `Backend≥3`, `QA≥2`, `DE≥3`), paralelkan tim pada cabang independen (`P-FNE-03`), dan perketat *change control*. Hindari *overstaffing* melewati titik jenuh. |
| **Sekuensial & *Risk-Driven*** | `P-FNE-04, 05, 06, 08` | Jalur kritis linier; variasi tim menghasilkan `0%` efek; kepadatan risiko tinggi (`1,08–3,00` risiko/akt); `ΔRisiko` hingga `+83%`. | Fokuskan anggaran pada mitigasi risiko aktif, lindungi *buffer* jadwal, serta lakukan restrukturisasi dependensi (*fast-tracking*) atau *re-baselining* pada kasus ekstrem (`P-FNE-04`). |

Penelitian ini memiliki empat keterbatasan yang perlu diperhatikan. Pertama, jumlah iterasi per workbook dibatasi `N = 100` agar seluruh rumus hidup tetap responsif dibuka pada aplikasi spreadsheet desktop (seperti ONLYOFFICE/Excel), sehingga galat baku maksimum berada di sekitar `5%`. Kedua, setiap risiko dipetakan secara 1-ke-1 ke satu aktivitas kritis representatif berbasis kesesuaian domain (bukan acak ke seluruh jadwal di tengah eksekusi seperti versi `v2`), walaupun uji silang pada Tabel 5 menunjukkan konsistensi agregat yang kuat. Ketiga, peluang CR dan faktor mitigasi disampel dari distribusi seragam pada rentang yang ditentukan; proyek nyata bisa mengikuti distribusi miring (*triangular/beta*). Keempat, aturan antrean resource masih menggunakan FCFS statis tanpa *dynamic re-prioritization* saat proyek sedang berjalan.

---

## 4. Kesimpulan dan Saran

Berdasarkan simulasi *Monte Carlo* berbasis spreadsheet pada delapan subproyek Super ERP Farm Nation Enterprise (`337` aktivitas, `148` risiko, `66` baris konfigurasi skenario), diperoleh empat kesimpulan utama:
1. **Profil risiko *baseline* sangat heterogen:** pada kondisi normal (`CR = 10%`, `f = 0,40`), probabilitas keterlambatan `> 5% T` berkisar dari **`1,0%`** (`P-FNE-02`) hingga **`98,0%`** (`P-FNE-04`), dengan rata-rata portofolio **`45,9%`** (`+7,93` hari) dan rata-rata eskalasi `> 10% T` sebesar **`13,8%`**.
2. **Dampak sumber daya bersifat non-linear dan terikat struktur dependensi:** kekurangan peran kritis mendorong keterlambatan ke **`100,0%`** (`Backend=1` di `P-FNE-02` telat `+91,73 h`; `Backend=2` di `P-FNE-07` masih `100,0%`), tetapi terdapat titik jenuh (`DevOps=2` di `P-FNE-01` identik dengan `3`). Paralelisasi 2 Tim Scrum menghapus keterlambatan `P-FNE-03` (`61,0% → 0,0%`), sementara penambahan tim tidak berpengaruh (`0,0%`) pada empat subproyek berantai sekuensial (`P-FNE-04, 05, 06, 08`).
3. **Ketidakpastian CR dan mitigasi risiko menggeser peluang keterlambatan secara masif:** rata-rata `ΔCR` mencapai **`+63,3%`** (`22,1% → 85,4%`) dan `ΔRisiko` mencapai **`+57,4%`** (`20,6% → 78,0%`). Subproyek beraktivitas banyak dengan rasio risiko rendah (`P-FNE-01, 02, 07`) bersifat *CR-driven*, sedangkan subproyek padat risiko (`P-FNE-04, 05, 08`) bersifat *risk-driven*.
4. **Akurasi dan transparansi model terverifikasi penuh:** seluruh `759.291` formula berjalan dengan `0` kesalahan, `0/337` perbedaan jadwal terhadap PMP/`v2`, `8/8` konsistensi modus, `48/48` cek otomatis `LULUS`, serta kesesuaian erat terhadap benchmark `1.000` iterasi (kalibrasi `P-FNE-08` tepat `+3,41 h`).

Untuk penelitian selanjutnya disarankan tiga pengembangan: (1) memperluas eksperimen ke `N ≥ 1.000` iterasi menggunakan distribusi *triangular/beta* yang terkalibrasi dari log proyek historis; (2) menguji aturan penjadwalan dinamis seperti *shortest processing time* atau *critical ratio* serta *fast-tracking* pada subproyek sekuensial ekstrem (`P-FNE-04`); dan (3) mengintegrasikan keluaran simulasi dengan pemodelan probabilistik berbasis *machine learning* terkalibrasi (*Logistic Regression*, *Random Forest*, *Gradient Boosting*) untuk *early warning system* real-time pada tahap monitoring proyek.

---

## Daftar Pustaka

Batselier, J., & Vanhoucke, M. (2015). Evaluation of deterministic state-of-the-art forecasting approaches for project duration based on earned value management. *International Journal of Project Management*. Elsevier.

Browning, T. R., & Yassine, A. A. (2010). Resource-constrained multi-project scheduling: Priority rule performance revisited. *International Journal of Production Economics*, 126(2), 212–228. Elsevier.

Choetkiertikul, M., Dam, H. K., Tran, T., & Ghose, A. (2017). Predicting the delay of issues with due dates in software projects. *Empirical Software Engineering*. Springer.

Gondia, A., Siam, A., El-Dakhakhni, W., & Nassar, A. H. (2020). Machine learning algorithms for construction projects delay risk prediction. *Journal of Construction Engineering and Management*, 146(1), 04019085. ASCE.

Larson, E. W., & Gray, C. F. (2021). *Project management: The managerial process* (8th ed.). McGraw-Hill.

Law, A. M. (2015). *Simulation modeling and analysis* (5th ed.). McGraw-Hill.

Project Management Institute. (2017). *A guide to the project management body of knowledge (PMBOK Guide)* (6th ed.). Project Management Institute.

Wauters, M., & Vanhoucke, M. (2016). A comparative study of artificial intelligence methods for project duration forecasting. *Expert Systems with Applications*, 46, 249–261. Elsevier.
