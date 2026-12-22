# Deskripsi Penelitian (Draf Revisi Sesuai Arahan Pak Yaqin)

> **Catatan:** Dokumen ini adalah **draf penyesuaian** terhadap [`Deskripsi_Penelitian.md`](Deskripsi_Penelitian.md) (dokumen asli tugas dari dosen tidak ditimpa/tetap utuh sebagai arsip).  
> Seluruh isi diselaraskan dengan hasil bimbingan Pak Yaqin (**7 Oktober & 17 Desember 2026**) serta implementasi aktif di [`spreadsheet/PRE-02_Simulasi_Utama.xlsx`](spreadsheet/PRE-02_Simulasi_Utama.xlsx).

**Judul Penelitian (tetap):**  
**PRE-02: Prediksi Probabilitas Keterlambatan Proyek Multi Sumber Daya Terbatas**

---

## Ringkasan Perubahan dari Deskripsi Asli

| Bagian | Deskripsi Asli | Draf Revisi |
| :--- | :--- | :--- |
| Fokus & Konteks | Prediksi probabilitas dari kondisi aktual tahap monitoring | Simulasi probabilistik berbasis jadwal rencana (*Baseline* $T$) dengan batasan **multi sumber daya terbatas** (studi kasus `P-FNE-01`, PMP-01) |
| Sumber Data | Data historis proyek-proyek sebelumnya | Dokumen perencanaan **PMP-01 Super ERP FNE** (40 aktivitas, 16 personel, 17 risiko) + simulasi acak *Monte Carlo* 100 iterasi |
| Variabel Bebas ($X$) | 7 fitur monitoring ML (banyak belum dipakai di skenario) | 3 kelompok perlakuan yang diuji langsung (Sumber Daya, CR, Mitigasi Risiko) + aturan *dependency* & antrean FCFS |
| Variabel Terikat ($Y$) | Probabilitas keterlambatan (0–1) | Probabilitas terlambat dengan ambang tegas PMP-01 (`> 5% T` & eskalasi `> 10% T`), keparahan telat (hari), rentang min–maks, & modus |
| Metodologi & Eksperimen | *Supervised learning* (4 model ML + kalibrasi) | **Simulasi *Monte Carlo* di spreadsheet** (`S0` *Baseline* vs `S1a–S3b` perlakuan $X \rightarrow Y$); *4 model ML* diposisikan sebagai **opsi lanjutan/pelengkap** (menunggu konfirmasi Pak Yaqin) |
| Metrik Evaluasi | Hanya metrik ML (*Brier, Log Loss, ROC-AUC, ECE*) | Metrik simulasi wajib Pak Yaqin (`% tepat waktu vs % terlambat`, `ΔP vs S0`, galat baku, rata-rata/median telat, min–maks, distribusi & modus); metrik ML opsional |

---

## 1. Deskripsi Penelitian

Penelitian ini bertujuan membangun model simulasi yang dapat memprediksi **probabilitas keterlambatan suatu proyek dengan multi sumber daya terbatas** secara kuantitatif (bernilai `0`–`1` atau `0%`–`100%`).

Berbeda dengan pendekatan klasifikasi biner yang hanya memberi label "terlambat / tidak", penelitian ini menghasilkan **peluang numerik beserta sebaran hari penyelesaian** dari jadwal rencana proyek (*Baseline* $T$). Dengan membandingkan kondisi normal (*Baseline*) terhadap berbagai skenario gangguan dan keterbatasan sumber daya, model berfungsi sebagai **sistem peringatan dini (*early warning system*)** agar manajer proyek mengetahui faktor mana yang paling memicu keterlambatan dan tindakan pencegahan apa yang paling efektif.

Studi kasus pilot saat ini menggunakan **subproyek `P-FNE-01` (*Foundation & Core Platform*, Super ERP Farm Nation Enterprise)** yang terdiri atas **40 aktivitas**, **16 personel** lintas 6 peran (*PM, DevOps, Backend, Frontend, Security, QA*), dan **17 risiko** dari dokumen PMP-01.

---

## 2. Variabel Penelitian

### A. Variabel Bebas ($X$) — Kondisi & Perlakuan yang Disetel dalam Skenario
1. **Keterbatasan / kapasitas sumber daya manusia:** jumlah personel aktif pada peran kunci (*DevOps* dan *Backend*) yang memicu antrean pekerjaan (*FCFS*).
2. **Frekuensi perubahan (*Change Request* / CR):** peluang munculnya perubahan lingkup per aktivitas (beserta kelas kesulitan rendah `10–20%`, sedang `30%`, tinggi `50%`).
3. **Efektivitas mitigasi risiko (*Risk Register*):** faktor mitigasi `f` yang meredam dampak jadwal risiko dari level 1–5 PMP-01 §9.3.1 (Level 1 = `0,5%`, Level 2 = `3,0%`, Level 3 = `7,5%`, Level 4 = `15,0%`, Level 5 = `25,0%`).
4. **Struktur ketergantungan (*dependency*) — aturan dasar jadwal:** relasi *predecessor* antar-aktivitas dan antrean petugas pada jadwal kerja (*FCFS*).

*(Catatan sinkronisasi: 3 variabel monitoring pada draf asli — progres aktual vs rencana, sisa waktu ke deadline, dan backlog tersisa — hanya digunakan bila tahap pemodelan *Machine Learning* lanjutan tetap diminta oleh dosen pembimbing.)*

### B. Variabel Terikat ($Y$) — Keluaran Simulasi
- **Probabilitas keterlambatan utama ($P > 5\% T$):** proporsi dari 100 iterasi yang selesai melewati batas toleransi **PMP-01 *Change Control*** ($T + 5\% T = 137{,}55$ hari untuk `P-FNE-01`, dengan $T = 131$ hari).
- **Probabilitas keterlambatan eskalasi ($P > 10\% T$):** proporsi iterasi yang melewati batas eskalasi Sponsor ($144{,}10$ hari).
- **Tingkat keparahan & sebaran:** rata-rata/median hari keterlambatan, batas bawah (minimum hari selesai), batas atas (maksimum hari selesai), dan rentang paling sering muncul (modus).

---

## 3. Metodologi Penelitian

Penelitian menggunakan **pendekatan simulasi *Monte Carlo* berbasis spreadsheet** yang transparan, berulang (*reproducible*), dan mudah diaudit (1 file utama: [`PRE-02_Simulasi_Utama.xlsx`](spreadsheet/PRE-02_Simulasi_Utama.xlsx)):

1. **Ekstraksi & Penjadwalan Dasar:** mengambil daftar aktivitas, durasi, *predecessor*, ketersediaan personel, dan *risk register* dari PMP-01. Jadwal rencana *Baseline* dihitung dengan aturan ketergantungan dan antrean sumber daya **FCFS** hingga diperoleh patokan $T = 131$ hari kerja.
2. **Pemodelan Ketidakpastian (Bilangan Acak `RAND()`):** setiap iterasi (*universe*) mengundi kejadian CR (peluang, kelas kesulitan, besar tambahan durasi) dan kejadian 17 risiko PMP-01. Seluruh skenario memakai **100 baris bilangan acak yang sama (*Common Random Numbers*)** agar perbandingan pengaruh $X \rightarrow Y$ bersifat adil.
3. **Saklar Reproduksibilitas:** sel `Parameter_Skenario!C6` menyediakan mode beku (`1`, hasil stabil untuk pelaporan) dan mode `RAND()` hidup (`0`, untuk uji acak ulang langsung).
4. **Pendekatan Lanjutan — *Machine Learning* (Opsional, Menunggu ACC):** bila tetap diminta sebagai pelengkap, data hasil simulasi dapat digunakan untuk melatih dan mengkalibrasi model *Logistic Regression*, *Random Forest*, *Gradient Boosting*, dan *Neural Network*.

---

## 4. Desain Eksperimen (Pola Kausal $X \rightarrow Y$)

Setiap eksperimen dijalankan sebanyak **100 iterasi (*100 universe*)** lalu dibandingkan langsung terhadap *Baseline* (`S0`):

| Eksperimen | Kode | Nama Skenario | Variabel Bebas Disetel ($X$) | Determ. (hari) | Tujuan |
| :--- | :-: | :--- | :--- | :-: | :--- |
| **Eksperimen 0** | **`S0`** | ***Baseline* (Normal)** | 16 orang penuh, CR `10%`, mitigasi `f = 0,40` *(kalibrasi PMP-08 §9.6.2)* | 131 | Mengukur peluang & sebaran keterlambatan alami tanpa intervensi tambahan |
| **Eksperimen 1** | `S1a` | Resource Ketat: DevOps=1 | DevOps dipangkas menjadi **1 orang** (dari 3), CR `10%`, `f = 0,40` | 136 | Mengukur sensitivitas jadwal terhadap *bottleneck* peran DevOps |
| **Eksperimen 1** | `S1b` | Resource Sangat Ketat: Backend=1 | Backend dipangkas menjadi **1 orang** (dari 5), CR `10%`, `f = 0,40` | 171 | Mengukur dampak ekstrem *bottleneck* peran Backend |
| **Eksperimen 2** | `S2a` | Change Control Ketat: CR=5% | Peluang CR ditekan ke **`5%`**, 16 orang, `f = 0,40` | 131 | Menguji efektivitas pengendalian perubahan terhadap penurunan keterlambatan |
| **Eksperimen 2** | `S2b` | Perubahan Tinggi: CR=25% | Peluang CR dinaikkan ke **`25%`**, 16 orang, `f = 0,40` | 131 | Menguji lonjakan risiko keterlambatan saat perubahan tidak terkendali |
| **Eksperimen 3** | `S3a` | Mitigasi Risiko Kuat: `f = 0,20` | Dampak risiko ditekan ke **20%**, 16 orang, CR `10%` | 131 | Menguji seberapa besar mitigasi kuat menekan peluang & ekor keterlambatan |
| **Eksperimen 3** | `S3b` | Tanpa Mitigasi Risiko: `f = 1,00` | Dampak risiko masuk **100% penuh**, 16 orang, CR `10%` | 131 | Mengukur kondisi terburuk risiko tanpa tindakan pencegahan |
| *(Opsional)* **Lanjutan** | — | Pemodelan Probabilistik ML | Fitur monitoring dari dataset simulasi → LR, RF, GB, NN + kalibrasi | — | *Hanya dijalankan jika Pak Yaqin tetap meminta pemodelan ML sebagai pelengkap* |

*(Validasi otomatis di spreadsheet memastikan keenam pemeriksaan konsistensi — jumlah 100 iterasi, penjumlahan persen 100%, min $\le$ rata-rata $\le$ maks, $P(>10\%) \le P(>5\%)$, serta monotonisitas CR dan mitigasi risiko — seluruhnya berstatus `LULUS`.)*

---

## 5. Metrik Evaluasi

### A. Metrik Utama (Simulasi & Perbandingan Skenario)
- **Persentase Tepat Waktu vs Terlambat:** $P(\le 5\% T)$ vs $P(> 5\% T)$ dan eskalasi $P(> 10\% T)$.
- **Galat Baku (*Standard Error*):** $\text{SE} = \sqrt{P(1-P)/N}$ (dengan $N = 100$).
- **Selisih Pengaruh ($\Delta P$ vs `S0`):** kenaikan atau penurunan probabilitas keterlambatan tiap skenario dibanding kondisi normal.
- **Keparahan Keterlambatan:** rata-rata dan median (P50) keterlambatan dalam hari kerja.
- **Sebaran Waktu Penyelesaian:** batas bawah (minimum hari), batas atas (maksimum hari), grafik distribusi frekuensi (histogram), dan rentang yang paling sering muncul (**modus** kelas 3 hari).

### B. Metrik Opsional (Hanya Jika Tahap ML Dipertahankan)
- *Brier Score*, *Log Loss*, *ROC-AUC*, *Calibration Curve*, *Expected Calibration Error* (ECE), serta *Threshold Analysis*.

---

## 6. Kontribusi Ilmiah

* Menghasilkan kerangka simulasi **berbasis spreadsheet yang transparan, ringan, dan dapat diuji ulang** untuk memprediksi probabilitas keterlambatan proyek *multi sumber daya terbatas*.
* Mengkuantifikasi secara komparatif pengaruh **keterbatasan sumber daya**, **frekuensi perubahan (CR)**, dan **mitigasi risiko** ($X \rightarrow Y$) terhadap peluang dan keparahan keterlambatan jadwal.
* Membantu *project manager* memprioritaskan intervensi paling berdampak (menjaga kapasitas peran kritis, memperketat kontrol CR, dan memperkuat mitigasi risiko) sejak tahap perencanaan.

---

## 7. Dua Poin Konfirmasi Terbuka untuk Pak Yaqin

1. **Cakupan Subproyek:** apakah eksperimen cukup diperdalam pada **`P-FNE-01`** saja (sebagai studi kasus representatif), atau perlu direplikasi ke seluruh **`P-FNE-02` s.d. `P-FNE-08`**?
2. **Posisi *Machine Learning*:** apakah 4 model ML (LR, RF, GB, NN) pada [`Deskripsi_Penelitian.md`](Deskripsi_Penelitian.md) asli **dilepas/dijadikan saran penelitian lanjutan**, atau tetap dijalankan sebagai **eksperimen tahap kedua (pelengkap)** di atas dataset hasil simulasi?
