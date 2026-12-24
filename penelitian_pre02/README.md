# PRE-02 — Prediksi Probabilitas Keterlambatan Proyek Multi Sumber Daya Terbatas

File penelitian PRE-02 (tugas besar Manajemen Proyek 2026) — telah diperluas ke **seluruh 8 subproyek Super ERP FNE (`P-FNE-01` s.d. `P-FNE-08`)** sesuai revisi bimbingan Pak Yaqin (`mp-new-01.m4a`, 22 Des 2026).

| Berkas | Isi |
| --- | --- |
| **`paper/Paper_PustakaData_PRE-02.docx`** | **Naskah siap submit Template Jurnal Pustaka Data 2026 (5 persamaan OMML, 5 gambar 300 DPI ≤ 14 cm, 7 tabel, 4 seksi etika, 24 referensi IEEE / 21 DOI aktif termasuk 5 karya jurnal Dr. M. Ainul Yaqin).** |
| `scripts/build_paper_pustakadata.py` | Skrip generator resmi `Paper_PustakaData_PRE-02.docx` dari template 2026 + flowchart `gambar0_alur_penelitian.png`. |
| `scripts/audit_pustakadata_pre02.py` | Skrip audit kepatuhan 100% terhadap syarat Template Jurnal Pustaka Data 2026. |
| `paper/Draf_Paper_PRE-02.docx` | Draf awal paper IMRAD (sebelum adaptasi template resmi 2026). |
| `paper/Draf_Paper_PRE-02.md` | Sumber Markdown draf naskah paper IMRAD lengkap (Abstrak ID/EN, Pendahuluan, Metode, Hasil & Pembahasan, Kesimpulan, Daftar Pustaka). |
| `paper/gambar/` | 5 gambar publikasi 300 DPI (`gambar0` alur penelitian + `gambar1`–`gambar4` hasil simulasi) yang dibangkitkan langsung dari `PRE-02_Rekap_8_Subproyek.xlsx`. |
| `scripts/build_paper_assets.py` | Skrip generator 4 grafik + konversi `.md → .docx` + audit otomatis 95 angka naskah. |
| **`spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx`** | **Rekap eksekutif utama (`32,6 KB`, 6 sheet, 4 grafik):** tab panduan `Profil_8_Subproyek`, perbandingan *Baseline* (`S0`), variasi resource bertingkat (`1, 2, 3`), rentang acak CR (`0–5%` vs `20–25%`), dan rentang acak mitigasi risiko (`10–20%` vs `80–100%`) lintas 8 subproyek (rumus hidup terverifikasi). |
| **`spreadsheet/PRE-02_Simulasi_P01.xlsx` .. `P08.xlsx`** | **8 berkas simulasi rinci (100% rumus hidup + 6 cek otomatis `LULUS`):** 100 iterasi *Common Random Numbers* per skenario, lengkap dengan histogram, perbandingan, dan tabel bantu modus. |
| `Ringkasan_Eksperimen_8_Subproyek.md` | Ringkasan angka hasil 8 subproyek + validasi benchmark + profil tiap subproyek + poin temuan ilmiah siap pakai untuk draf Bab Hasil & Pembahasan paper OJS 2680. |
| `CHECKLIST_PROGRES.md` | Ceklis progres 5 fase (terbaru: pasca bimbingan `mp-new-01.m4a` & audit akurasi penuh, menuju bimbingan besok siang). |
| `scripts/build_semua_subproyek.py` | Skrip generator terpadu pembangun 8 file `P01..P08` + 1 file rekap master. |
| `scripts/verify_semua_subproyek.py` | Skrip audit independen (`759.291` formula, `0/337` diff jadwal vs `v2`, `8/8` modus konsisten, paritas `Rekap` & benchmark paper). |
| `Ringkasan_Eksperimen_P01.md` | *(Pilot)* Ringkasan awal pilot `P-FNE-01` (sebelum perluasan ke 8 subproyek). |
| `scripts/build_simulasi_utama.py` | *(Pilot)* Skrip awal pilot `P-FNE-01`. |
| `JUDUL.md` | Judul penelitian |
| `Deskripsi_Penelitian.md` | Deskripsi penelitian: tujuan, variabel, metodologi, desain eksperimen |
| `progres_penelitian_MP.md` | Urutan progres penelitian (8 pertemuan) |
| `transkrip_bimbingan/` | Transkrip bimbingan 17 Des 2026 (2 versi: ASR Whisper & verbatim multi-audio). |
| `spreadsheet/arsip_lama/` | *(Arsip)* 26 berkas spreadsheet versi v1/v2 + pilot awal `PRE-02_Simulasi_Utama_v1_P01_lama.xlsx`. |
