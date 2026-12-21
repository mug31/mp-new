# PRE-02 — Prediksi Probabilitas Keterlambatan Proyek Multi Sumber Daya Terbatas

File penelitian PRE-02 (tugas besar Manajemen Proyek 2026), telah dimampatkan ke **1 spreadsheet utama** (`spreadsheet/PRE-02_Simulasi_Utama.xlsx`) sesuai arahan bimbingan Pak Yaqin 17 Desember 2026.

| Berkas | Isi |
| --- | --- |
| **`spreadsheet/PRE-02_Simulasi_Utama.xlsx`** | **Spreadsheet kerja utama (1 file, 13 sheet, ~1,2 MB):** simulasi 100 iterasi *Baseline* (`S0`) + 6 skenario perlakuan ($X \rightarrow Y$: Resource, CR, Mitigasi Risiko) untuk pilot `P-FNE-01` (40 aktivitas, 16 personel, 17 risiko PMP-01). 100% rumus hidup portabel + 2 grafik + 6 cek otomatis. |
| `Ringkasan_Eksperimen_P01.md` | Ringkasan hasil *Baseline*, tabel perbandingan 7 skenario, kesimpulan bimbingan, dan panduan demo `F9`. |
| `CHECKLIST_PROGRES.md` | Ceklis progres 5 fase (posisi saat ini, status selesai/belum, 2 pertanyaan kunci bimbingan, dan log catatan). |
| `scripts/build_simulasi_utama.py` | Skrip Python pembangun ulang `PRE-02_Simulasi_Utama.xlsx` (data dibaca dari arsip `P01`, nilai cache `<v>` dan `fullCalcOnLoad="1"` diisi otomatis). |
| `JUDUL.md` | Judul penelitian |
| `Deskripsi_Penelitian.md` | Deskripsi penelitian: tujuan, variabel, metodologi, desain eksperimen |
| `progres_penelitian_MP.md` | Urutan progres penelitian (8 pertemuan) |
| `transkrip_bimbingan/transkrip.txt` | Transkrip rekaman bimbingan 17 Des 2026 (±24:41, ASR Whisper large-v3), dikelompokkan per potongan menit:detik |
| `transkrip_bimbingan/transkrip_kasar_timestamp.txt` | Transkrip mentah per kalimat dengan timestamp detik |
| `transkrip_bimbingan/Transkrip_dan_Analisis_Bimbingan_P3_Pa_Yakin.md` | Transkrip lengkap 100% verbatim (terverifikasi silang 4 file audio) + analisis metodologi & skenario eksperimen arahan Pak Yakin |
| `transkrip_bimbingan/Log_Percakapan_Transkrip_dan_Diskusi_P3.md` | Arsip lengkap percakapan AI (transkripsi, penyelarasan audio, dan diskusi pencocokan konsep simulasi *baseline* vs perlakuan $X \rightarrow Y$) |
| `spreadsheet/arsip_lama/versi_v1_1000iterasi/P-FNE-0X.xlsx` | *(Arsip)* Workbook lama per subproyek (versi naskah submit awal): jadwal rencana, 1 iterasi CR dengan rumus hidup, jadwal per orang, 1000 iterasi. |
| `spreadsheet/arsip_lama/versi_v2_rumus/PRE-02_simulasi_rumus_P0X.xlsx` | *(Arsip)* Draf v2: simulasi, fitur ML, dan label seluruhnya rumus spreadsheet, 1000 iterasi per subproyek (file besar, P02 ±91 MB). |
| `spreadsheet/arsip_lama/versi_v2_rumus/PRE-02_simulasi_rumus_P0X_50iterasi.xlsx` | *(Arsip)* Versi ringan 50 iterasi dari workbook v2. |
| `spreadsheet/arsip_lama/versi_v2_rumus/PRE-02_simulasi_rumus_gabungan.xlsx` | *(Arsip)* Gabungan 8 workbook v2 (85 sheet, 50 iterasi per subproyek). |
| `spreadsheet/arsip_lama/versi_v2_rumus/PRE-02_sesuai_paper.xlsx` | *(Arsip)* Parameter, register risiko, dan ringkasan 8 subproyek dengan `COUNTIFS` dari dataset paper. |
