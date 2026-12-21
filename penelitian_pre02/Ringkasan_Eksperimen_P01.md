# Ringkasan Eksperimen Simulasi `P-FNE-01` (PRE-02)

Dokumen ini merangkum isi dan hasil utama dari **satu spreadsheet kerja utama**:
[`spreadsheet/PRE-02_Simulasi_Utama.xlsx`](spreadsheet/PRE-02_Simulasi_Utama.xlsx) (13 sheet, ~1,2 MB, 100% rumus hidup portabel Excel/LibreOffice/Google Sheets), yang disusun mengikuti arahan bimbingan Pak Yaqin tanggal 17 Desember 2026:
**Jadwal Rencana ($T$) $\rightarrow$ Simulasi *Baseline* ($S_0$, 100 iterasi) $\rightarrow$ Perlakuan Variabel Bebas ($X$) $\rightarrow$ Perbandingan Probabilitas Keterlambatan ($Y$).**

---

## 1. Peta Singkat `PRE-02_Simulasi_Utama.xlsx`

| No | Sheet | Peran |
| :-: | :--- | :--- |
| 1 | `README` | Panduan singkat, definisi ambang telat PMP-01, cara ubah parameter & demo `F9`. |
| 2 | `Hasil_dan_Perbandingan` | **Halaman utama bimbingan:** laporan *Baseline* lengkap, histogram distribusi, tabel perbandingan 7 skenario, 2 grafik batang, dan 6 pemeriksaan otomatis (`LULUS`/`GAGAL`). |
| 3 | `Parameter_Skenario` | Pusat kendali input kuning (batas telat, saklar acak `1=Beku`/`0=RAND()`, kelas CR, skala dampak risiko, dan matriks 7 skenario). |
| 4 | `Jadwal_dan_Resource` | 40 aktivitas PMP-01 §4.2.1, *predecessor*, petugas & antrean FCFS (`S0`, `S1a`, `S1b`), dan 16 personel tim PMP-01 §4.6.1. |
| 5 | `Risiko` | 17 risiko PMP-01 §12.5.1, peluang, level dampak, dampak efektif *baseline*, dan pemetaan 1-ke-1 ke aktivitas terdampak. |
| 6 | `Bilangan_Acak` | 100 iterasi (*100 universe*) × 137 kolom *Common Random Numbers* (saklar beku / `RAND()` hidup). |
| 7–13 | `Sim_S0_Baseline` s.d. `Sim_S3b_Tanpa_Mitigasi` | 7 sheet simulasi ringkas (100 baris iterasi, kolom ringkasan `A:I` + durasi & waktu selesai `A01..A40`). |

> **Demo langsung saat bimbingan:** ubah `Parameter_Skenario!C6` dari `1` ke `0`, lalu tekan `F9` (Excel) atau `Ctrl+Shift+F9` (LibreOffice). Seluruh 7 skenario serentak mengundi *100 universe* baru yang sama persis (*Common Random Numbers*).

---

## 2. Hasil Lengkap Simulasi *Baseline* (`S0` — Kondisi Normal, 100 Iterasi)

- **Subproyek:** `P-FNE-01` (*Foundation & Core Platform*, 40 aktivitas, 16 personel, 17 risiko).
- **Patokan Jadwal Rencana ($T$):** **131,00 hari kerja** (tanpa gangguan CR/risiko, sudah memperhitungkan antrean FCFS 16 personel).
- **Ambang Batas Utama (PMP-01 *Change Control*):** terlambat jika selesai **$> 137{,}55$ hari** ($> 5\% T$).
- **Ambang Eskalasi (PMP-01):** eskalasi Sponsor jika selesai **$> 144{,}10$ hari** ($> 10\% T$).

| Metrik *Baseline* (`S0`) | Nilai | Keterangan |
| :--- | :---: | :--- |
| Tepat Waktu ($\le 5\% T$) | **65 iterasi (65,0%)** | Selesai $\le 137{,}55$ hari |
| Terlambat ($> 5\% T$) — $P(\text{telat utama})$ | **35 iterasi (35,0%)** | Galat baku $\text{SE} = 4{,}8\%$ |
| Terlambat Eskalasi ($> 10\% T$) | **2 iterasi (2,0%)** | Selesai $> 144{,}10$ hari |
| Rata-rata Hari Selesai | **137,02 hari** | Rata-rata telat **+6,02 hari** |
| Median Hari Selesai (P50) | **136,76 hari** | Median telat **+5,76 hari** |
| Batas Bawah (Minimum) | **132,29 hari** | Paling cepat selesai (+1,29 hari vs $T$) |
| Batas Atas (Maksimum) | **145,37 hari** | Paling lama selesai (+14,37 hari vs $T$) |
| Rentang Paling Sering Muncul (Modus) | **134–137 hari (49%)** | Kelas interval 3 hari dari patokan $T = 131$ |

### Distribusi Frekuensi Hari Selesai *Baseline* (`S0`)

| Rentang (hari) | Frekuensi (dari 100 iterasi) | Persentase |
| :--- | :---: | :---: |
| 131–134 | 7 | 7,0% |
| **134–137** *(modus)* | **49** | **49,0%** |
| 137–140 | 29 | 29,0% |
| 140–143 | 12 | 12,0% |
| 143–146 | 3 | 3,0% |
| > 146 | 0 | 0,0% |
| **Total** | **100** | **100,0%** |

---

## 3. Perbandingan Antar-Skenario ($X \rightarrow Y$, 100 Iterasi per Skenario)

| Kode | Nama Skenario | Variabel Bebas Disetel ($X$) | Determ. (hari) | Tepat Waktu ($\le 5\% T$) | Terlambat $> 5\% T$ ($Y$) | $\Delta P$ vs `S0` | Terlambat $> 10\% T$ | Rata-rata Selesai | Rata-rata Telat | Min – Maks (hari) | Modus (3 hari) |
| :--- | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **`S0`** | **Baseline (Normal)** | Resource penuh 16 org, CR 10%, $f=0{,}4$ | 131 | 65,0% | **35,0%** | 0,0% | 2,0% | 137,02 | +6,02 | 132,29 – 145,37 | 134–137 (49%) |
| `S1a` | Resource Ketat: DevOps=1 | DevOps dibatasi 1 org, CR 10%, $f=0{,}4$ | 136 | 1,0% | **99,0%** | **+64,0%** | 20,0% | 142,02 | +11,02 | 137,29 – 150,37 | 140–143 (48%) |
| `S1b` | Resource Sangat Ketat: Backend=1 | Backend dibatasi 1 org, CR 10%, $f=0{,}4$ | 171 | 0,0% | **100,0%** | **+65,0%** | 100,0% | 177,98 | +46,98 | 172,89 – 185,77 | 176–179 (40%) |
| `S2a` | Change Control Ketat: CR=5% | Peluang CR ditekan ke 5%, 16 org, $f=0{,}4$ | 131 | 89,0% | **11,0%** | **−24,0%** | 0,0% | 135,23 | +4,23 | 132,22 – 140,59 | 134–137 (54%) |
| `S2b` | Perubahan Tinggi: CR=25% | Peluang CR naik ke 25%, 16 org, $f=0{,}4$ | 131 | 10,0% | **90,0%** | **+55,0%** | 22,0% | 141,69 | +10,69 | 133,32 – 152,32 | 140–143 (35%) |
| `S3a` | Mitigasi Risiko Kuat: $f=0{,}2$ | Dampak risiko ditekan ke 20%, 16 org, CR 10% | 131 | 79,0% | **21,0%** | **−14,0%** | 0,0% | 135,80 | +4,80 | 131,65 – 143,77 | 134–137 (44%) |
| `S3b` | Tanpa Mitigasi Risiko: $f=1{,}0$ | Dampak risiko penuh 100%, 16 org, CR 10% | 131 | 14,0% | **86,0%** | **+51,0%** | 13,0% | 140,70 | +9,70 | 134,23 – 150,62 | 140–143 (36%) |

---

## 4. Kesimpulan & Poin Presentasi untuk Bimbingan

1. **Sumber daya terbatas (*multi sumber daya terbatas*) adalah pemicu paling sensitif:** membatasi peran DevOps menjadi 1 orang (`S1a`) langsung melompatkan probabilitas keterlambatan dari **35% menjadi 99% (+64 poin persen)**; membatasi Backend menjadi 1 orang (`S1b`) membuat proyek **100% terlambat** bahkan melewati ambang eskalasi $> 10\% T$ dengan rata-rata keterlambatan **+46,98 hari**.
2. **Pengendalian *Change Request* (CR) memberi dampak penurunan terbesar yang cepat dicapai:** menekan frekuensi CR dari 10% ke 5% (`S2a`) menurunkan risiko keterlambatan dari **35% ke 11% (−24 poin persen)** dan menghilangkan kasus eskalasi $> 10\% T$ (0%), sedangkan CR tak terkendali 25% (`S2b`) melonjakkannya ke **90%**.
3. **Mitigasi risiko sangat menentukan ekor keterlambatan ekstrem:** tanpa mitigasi ($f = 1{,}0$, `S3b`), probabilitas telat melesat dari **35% ke 86%**, sedangkan mitigasi kuat ($f = 0{,}2$, `S3a`) menurunkannya ke **21%** dengan 0% kasus eskalasi $> 10\% T$.
4. **Seluruh 6 pemeriksaan validasi otomatis di spreadsheet berstatus `LULUS`** (jumlah iterasi, penjumlahan probabilitas 100%, batas min $\le$ rata-rata $\le$ maks, $P(>10\%) \le P(>5\%)$, monotonisitas CR, dan monotonisitas mitigasi risiko).

---

## 5. Regenerasi & Arsip

- Skrip pembangun ulang: [`scripts/build_simulasi_utama.py`](scripts/build_simulasi_utama.py) (`uv run --with openpyxl python3 penelitian_pre02/scripts/build_simulasi_utama.py`).
- 26 berkas spreadsheet lama disimpan utuh sebagai arsip cadangan di [`spreadsheet/arsip_lama/`](spreadsheet/arsip_lama/).
