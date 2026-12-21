# Ceklis Progres Penelitian PRE-02

> **Posisi Saat Ini:** **Fase 3 — Persiapan Bimbingan & Validasi Pak Yaqin**  
> **Fokus Kerja Aktif:** [`spreadsheet/PRE-02_Simulasi_Utama.xlsx`](spreadsheet/PRE-02_Simulasi_Utama.xlsx) (pilot `P-FNE-01`, 13 sheet, 100 iterasi × 7 skenario)  
> **Terakhir Diperbarui:** 21 Desember 2026

## Ringkasan Status per Fase

| Fase | Nama Fase | Status | Keterangan Singkat |
| :-: | :--- | :---: | :--- |
| **1** | Persiapan, Transkrip, & Perapihan Repo | **Selesai (100%)** | Transkrip 17 Des terverifikasi silang, 26 file lama diarsipkan. |
| **2** | Spreadsheet 1 File Utama `P-FNE-01` & Skenario $X \rightarrow Y$ | **Selesai (100%)** | `PRE-02_Simulasi_Utama.xlsx` jadi (~1,2 MB), 6/6 cek `LULUS`. |
| **3** | Uji Buka, Sinkronisasi Tim, & Bimbingan Pak Yaqin | **Sedang Berjalan** | Tinggal uji buka/demo `F9`, commit Git, lalu bimbingan. |
| **4** | Tindak Lanjut Pasca-ACC & Analisis Hasil (Pertemuan 6–7) | Belum Mulai | Menunggu keputusan cakupan & posisi ML dari Pak Yaqin. |
| **5** | Finalisasi Paper OJS 2680 & Slide Akhir (Pertemuan 8) | Belum Mulai | Setelah analisis hasil & pembahasan final. |

---

## Fase 1 — Persiapan, Transkrip, & Perapihan Repo (Selesai)
- [x] Mengumpulkan dokumen dasar penelitian ([`JUDUL.md`](JUDUL.md), [`Deskripsi_Penelitian.md`](Deskripsi_Penelitian.md), [`progres_penelitian_MP.md`](progres_penelitian_MP.md)).
- [x] Memverifikasi silang 2 versi transkrip bimbingan 17 Desember 2026 (`transkrip_bimbingan/`): versi ASR Whisper dan versi verbatim multi-audio.
- [x] Menyelaraskan inti arahan Pak Yaqin: *Jadwal Rencana ($T$) $\rightarrow$ Simulasi Baseline ($S_0$) $\rightarrow$ Perlakuan Variabel Bebas ($X$) $\rightarrow$ Perbandingan Probabilitas Keterlambatan ($Y$)*.
- [x] Memindahkan 26 berkas spreadsheet lama ke [`spreadsheet/arsip_lama/`](spreadsheet/arsip_lama/) (tanpa menghapus data) agar folder kerja bersih.

## Fase 2 — Spreadsheet 1 File Utama `P-FNE-01` & Skenario $X \rightarrow Y$ (Selesai)
- [x] Membuat skrip generator [`scripts/build_simulasi_utama.py`](scripts/build_simulasi_utama.py) yang membaca data 40 aktivitas, 16 personel, dan 17 risiko PMP-01 dari arsip `P01`.
- [x] Membangun 1 file utama [`spreadsheet/PRE-02_Simulasi_Utama.xlsx`](spreadsheet/PRE-02_Simulasi_Utama.xlsx) (13 sheet, `1.242,5 KB`, `75.612` rumus hidup portabel + nilai cache `<v>` + `fullCalcOnLoad="1"`).
- [x] Melengkapi laporan *Baseline* (`S0`, 100 iterasi): Tepat Waktu `65,0%` vs Terlambat `35,0%`, rata-rata `137,02` hari (`+6,02`), min–maks `132,29–145,37` hari, modus `134–137 hari (49%)`, plus tabel frekuensi & histogram.
- [x] Menambahkan 6 skenario perlakuan $X \rightarrow Y$ (`S1a` DevOps=1, `S1b` Backend=1, `S2a` CR=5%, `S2b` CR=25%, `S3a` $f=0{,}2$, `S3b` $f=1{,}0$) menggunakan *Common Random Numbers* (100 universe).
- [x] Memverifikasi 6/6 pemeriksaan otomatis (`LULUS`), 0 error rumus, dan konsistensi modus `B22 == M27`.
- [x] Menyusun ringkasan siap presentasi [`Ringkasan_Eksperimen_P01.md`](Ringkasan_Eksperimen_P01.md) dan memperbarui [`README.md`](README.md).

## Fase 3 — Uji Buka, Sinkronisasi Tim, & Bimbingan Pak Yaqin (Sedang Berjalan)
- [ ] Buka [`spreadsheet/PRE-02_Simulasi_Utama.xlsx`](spreadsheet/PRE-02_Simulasi_Utama.xlsx) di Excel / LibreOffice Calc / Google Sheets dan pastikan tata letak, 2 grafik batang, serta 6 status `LULUS` tampil rapi.
- [ ] Uji demo `F9`: ubah `Parameter_Skenario!C6` dari `1` ke `0`, tekan `F9` / `Ctrl+Shift+F9`, pastikan seluruh 7 skenario ikut berubah; lalu **kembalikan `C6` ke `1`**.
- [ ] Pahami alur rumus dasar pada 1 baris contoh di `Sim_S0_Baseline` (kolom `B`, `C`, `J`, `AX`) agar siap menjawab pertanyaan dosen.
- [ ] Commit & push perubahan di `mp-new` (arsip `arsip_lama/`, `PRE-02_Simulasi_Utama.xlsx`, `Ringkasan_Eksperimen_P01.md`, `CHECKLIST_PROGRES.md`, `scripts/`, dan transkrip `.md`) agar teman sekelompok memakai 1 file yang sama.
- [ ] Presentasikan hasil *Baseline* (`S0`) dan perbandingan 7 skenario ($X \rightarrow Y$) ke Pak Yaqin dengan pegangan [`Ringkasan_Eksperimen_P01.md`](Ringkasan_Eksperimen_P01.md).
- [ ] **Konfirmasi 2 keputusan kunci ke Pak Yaqin:**
  - [ ] Apakah cakupan penelitian cukup mendalam di `P-FNE-01` saja, atau wajib direplikasi ke `P-FNE-02` s.d. `P-FNE-08`?
  - [ ] Apakah bagian *Machine Learning* pada [`Deskripsi_Penelitian.md`](Deskripsi_Penelitian.md) tetap dimasukkan sebagai pelengkap, atau fokus penuh pada simulasi eksperimen $X \rightarrow Y$ di spreadsheet?
- [ ] Catat seluruh masukan/revisi baru Pak Yaqin di bagian **Log Pembaruan** di bawah.

## Fase 4 — Tindak Lanjut Pasca-ACC & Analisis Hasil (Pertemuan 6–7)
- [ ] Kerjakan penyesuaian pasca-bimbingan (revisi parameter/skenario atau perluasan ke `P-FNE-02..08` bila diminta Pak Yaqin).
- [ ] Jika ML diminta sebagai pelengkap, susun integrasi dataset & evaluasi model (Brier Score, Log Loss, ROC-AUC, Calibration Curve, ECE).
- [ ] Lengkapi draf bagian **Metodologi** (skenario $X \rightarrow Y$, asumsi, kalibrasi $f$, antrean FCFS) sesuai [`progres_penelitian_MP.md`](progres_penelitian_MP.md).
- [ ] Lengkapi draf bagian **Hasil & Pembahasan** (tabel *Baseline*, tabel & grafik 7 skenario, interpretasi pemicu paling sensitif, perbandingan literatur, keterbatasan, dan kesimpulan).

## Fase 5 — Finalisasi Paper OJS 2680 & Slide Akhir (Pertemuan 8)
- [ ] Masukkan tabel, grafik, dan interpretasi terbaru ke naskah lengkap IMRAD (ID naskah OJS 2680 — Jurnal Pustaka Data).
- [ ] Periksa konsistensi angka antara spreadsheet, tabel paper, abstrak, dan kesimpulan.
- [ ] Rapikan bahasa ilmiah, sitasi, dan daftar pustaka.
- [ ] Susun slide presentasi akhir hasil penelitian.
- [ ] Commit final & pastikan seluruh berkas pengumpulan sudah siap unggah.

---

## Log Pembaruan / Catatan Bimbingan

| Tanggal | Fase | Catatan / Keputusan | Tindak Lanjut |
| :--- | :-: | :--- | :--- |
| 2026-12-17 | 1 | Bimbingan P3 Pak Yaqin: fokus ke probabilitas keterlambatan, tampilkan *baseline* lengkap lalu bandingkan dengan skenario perlakuan $X \rightarrow Y$. | Bangun 1 spreadsheet utama `P-FNE-01`. |
| 2026-12-21 | 2 | `PRE-02_Simulasi_Utama.xlsx` selesai (`1.242,5 KB`, 13 sheet, 100 iterasi × 7 skenario, 6/6 `LULUS`); 26 file lama dipindah ke `arsip_lama/`. | Lanjut Fase 3: uji buka, commit Git, bimbingan. |
| *(isi setelah bimbingan)* | 3 | *(keputusan cakupan subproyek & posisi ML)* | *(langkah berikutnya)* |
