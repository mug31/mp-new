# Ceklis Progres Penelitian PRE-02

> **Posisi Saat Ini:** **Fase 4 — Penulisan Draf Paper (Besok Siang Bimbingan Berikutnya)**  
> **Fokus Kerja Aktif:** [`spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx`](spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx) + 8 file rinci `PRE-02_Simulasi_P01..P08.xlsx`  
> **Terakhir Diperbarui:** 22 Desember 2026

## Ringkasan Status per Fase

| Fase | Nama Fase | Status | Keterangan Singkat |
| :-: | :--- | :---: | :--- |
| **1** | Persiapan, Transkrip, & Perapihan Repo | **Selesai (100%)** | Transkrip 17 Des terverifikasi silang, 26 file lama diarsipkan. |
| **2** | Pilot 1 File Utama `P-FNE-01` (ACC Pak Yaqin) | **Selesai (100%)** | Sudah di-ACC di bimbingan `mp-new-01.m4a` (*"Bagus ini sudah!"*). |
| **3** | Revisi Variasi 1–2–3, Rentang Acak, & 8 Subproyek | **Selesai (100%)** | 8 file `P01..P08` + 1 rekap master (`32,6 KB`, 6 sheet incl. `Profil_8_Subproyek`), 0 error / 759.291 formula, 48/48 cek `LULUS`. |
| **4** | Penulisan Draf Paper (Metodologi, Hasil, Pembahasan) | **Siap Bimbingan** | Draf IMRAD lengkap (`.md` & `.docx` + 4 grafik 300 DPI) lolos audit 95 angka / `0` error. |
| **5** | Finalisasi Paper OJS 2680 & Slide Akhir (Pertemuan 8) | Belum Mulai | Setelah ACC draf paper oleh Pak Yaqin. |

---

## Fase 1 & 2 — Persiapan & Pilot `P-FNE-01` (Selesai)
- [x] Verifikasi silang 2 versi transkrip bimbingan 17 Des 2026 (`transkrip_bimbingan/`).
- [x] Rapikan 26 file lama ke [`spreadsheet/arsip_lama/`](spreadsheet/arsip_lama/).
- [x] Bangun pilot `P-FNE-01` (100 iterasi, 7 skenario, 6/6 cek `LULUS`) & perbaiki bug ONLYOFFICE (`B10 = =B9-B11`, rumus hidup modus kolom M).
- [x] Presentasi & ACC struktur simulasi oleh Pak Yaqin (rekaman `mp-new-01.m4a`).

## Fase 3 — Revisi Pak Yaqin & Perluasan ke 8 Subproyek (Selesai)
- [x] Variasi bertingkat sumber daya **`1, 2, 3` orang / tim** pada peran kunci tiap subproyek (termasuk `DevOps 1–2–3` & `Backend 1–2–3` di `P-FNE-01`).
- [x] Peluang *Change Request* (CR) berbasis rentang acak per iterasi: **`0%–5%`** (rendah), **`10%`** (*baseline*), **`20%–25%`** (tinggi).
- [x] Faktor mitigasi risiko (`f`) berbasis rentang acak per iterasi: **`0,10–0,20`** (kuat), **`0,40`** (*baseline*), **`0,80–1,00`** (minim mitigasi).
- [x] Perluas ke seluruh **8 subproyek (`P-FNE-01` s.d. `P-FNE-08`)**: total **337 aktivitas**, **148 risiko**, 100 iterasi *Common Random Numbers* per skenario.
- [x] Bangun [`spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx`](spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx) (`32,6 KB`, 6 sheet termasuk tab panduan `Profil_8_Subproyek`) dan [`Ringkasan_Eksperimen_8_Subproyek.md`](Ringkasan_Eksperimen_8_Subproyek.md).
- [x] Audit independen & perbaikan akurasi tinggi via [`scripts/verify_semua_subproyek.py`](scripts/verify_semua_subproyek.py): `759.291` formula (`0` error), `0/337` diff jadwal vs PMP/`v2` (`P-FNE-07` diperbaiki ke `T=128`), 148 pemetaan risiko domain, `8/8` modus `B22==M27`, `C6=1` tersinkron penuh, `48/48` cek `LULUS`, `0` diff `Rekap` vs `P01..P08`.

## Fase 4 — Penulisan Draf Paper untuk Besok Siang (Sedang Berjalan)
- [ ] Buka [`spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx`](spreadsheet/PRE-02_Rekap_8_Subproyek.xlsx) di ONLYOFFICE untuk memastikan 4 grafik dan tabel tampil rapi.
- [ ] Commit & push seluruh perubahan di `mp-new` agar teman kelompok memakai set file terbaru.
- [x] Susun **draf Bab Metodologi** (desain eksperimen $X \rightarrow Y$, 8 subproyek, variasi resource 1–2–3, rentang acak CR & mitigasi risiko, antrean FCFS, *Common Random Numbers*).
- [x] Susun **draf Bab Hasil** (tabel *Baseline* 8 subproyek, tabel & grafik pengaruh resource bertingkat, tabel & grafik rentang CR dan mitigasi risiko, serta validasi benchmark 1.000 iterasi).
- [x] Susun **draf Bab Pembahasan & Kesimpulan awal** (temuan titik jenuh `DevOps=2`, dikotomi *CR-driven* vs *Risk-driven*, tipologi 2 klaster, serta keterbatasan).
- [x] Format ulang naskah ke **template resmi Jurnal Pustaka Data 2026** ([`paper/Paper_PustakaData_PRE-02.docx`](paper/Paper_PustakaData_PRE-02.docx)) dengan header/footer CC BY 4.0, 5 persamaan OMML, 5 gambar ≤ 14 cm, 4 seksi etika 2026, dan 19 referensi IEEE ber-DOI aktif (`16` hyperlink).
- [ ] Bawa `PRE-02_Rekap_8_Subproyek.xlsx` + `paper/Paper_PustakaData_PRE-02.docx` ke bimbingan Pak Yaqin siang ini (lengkapi **No WA Mukti Baskara & Rafiq** sebelum submit OJS 2680).

## Fase 5 — Finalisasi Paper OJS 2680 & Slide Akhir (Belum Mulai)
- [ ] Finalisasi naskah lengkap IMRAD (OJS 2680 — Jurnal Pustaka Data).
- [ ] Cek konsistensi angka antara spreadsheet, tabel paper, abstrak, dan kesimpulan.
- [ ] Rapikan sitasi, daftar pustaka, dan bahasa ilmiah.
- [ ] Susun slide presentasi akhir.

---

## Log Pembaruan / Catatan Bimbingan

| Tanggal | Fase | Catatan / Keputusan | Tindak Lanjut |
| :--- | :-: | :--- | :--- |
| 2026-12-17 | 1 | Bimbingan P3: fokus ke probabilitas keterlambatan, *baseline* lengkap vs skenario $X \rightarrow Y$. | Bangun pilot 1 file `P-FNE-01`. |
| 2026-12-21 | 2 | Pilot `P-FNE-01` selesai & bug ONLYOFFICE (`B10`, warna, modus rumus) diperbaiki. | Bawa ke bimbingan Pak Yaqin. |
| 2026-12-22 | 3 | Bimbingan `mp-new-01.m4a`: ACC struktur model! Tambahan: variasi resource 1–2–3, CR & risiko pakai rentang acak, perluas ke 8 subproyek (`P-FNE-01..08`), lalu langsung nulis draf & balik besok siang. | 8 file `P01..P08` + 1 file rekap master selesai dibangun. |
| 2026-12-22 | 3 | Audit akurasi komprehensif: perbaiki tie-breaking FCFS (`P-FNE-07` `131→128`, 0/337 diff vs `v2`), pemetaan 148 risiko berbasis domain, penyeragaman modus `B22==M27` (`8/8`), reset `P01 C6=1`, rumus hidup di `Rekap`, plus sheet baru `Profil_8_Subproyek` (`32,6 KB`). | Verifikasi independen lolos (`759.291` formula, `0` error, `48/48 LULUS`). Lanjut Fase 4 (draf paper). |
| 2026-12-22 | 4 | Susun draf lengkap paper IMRAD (`paper/Draf_Paper_PRE-02.md` & `.docx`) + 4 grafik 300 DPI (`paper/gambar/`). | Audit 95 angka (`0` error), inspeksi visual 4 grafik lolos. |
| 2026-12-22 | 4 | Bangun & kroscek penuh naskah **Template Jurnal Pustaka Data 2026** (`paper/Paper_PustakaData_PRE-02.docx`, 9 hal., 5 persamaan OMML, 5 gambar ≤ 14 cm, 19 ref IEEE / 16 DOI terverifikasi Crossref, 4 seksi etika 2026): perbaiki DOI `[4]` & ko-penulis `[8]/[13]/[18]`, pembulatan `ROUND_HALF_UP` (`0,43`), subscript Word asli, kebersihan rels, dan lebar header Tabel 3–4. | Audit kepatuhan `LULUS 100%` (paritas sel-per-sel 5 tabel `0` mismatch, `0` subscript mentah, `16/16` hyperlink rels aktif). Siap bimbingan & submit OJS 2680 setelah No WA Mukti/Rafiq diisi. |
