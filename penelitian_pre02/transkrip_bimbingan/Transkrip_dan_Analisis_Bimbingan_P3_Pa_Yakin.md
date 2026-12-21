# Transkrip Lengkap & Analisis Bimbingan Riset — Pak Yakin (Project Management)

**Topik Riset:** *Prediksi Probabilitas Keterlambatan Proyek Multi Sumber Daya Terbatas*  
**Pembimbing:** Pak Yakin  
**Sumber Audio Utama:** `P3 mp pep pa yakin.wav` / `P3 mp pep pa yakin_compressed.mp3` (Durasi: `24:41`)  
**Sumber Audio Pendukung:** `MP_01.m4a` (`05:45`), `MP_02.m4a` (`02:19`), `MP_03.m4a` (`00:07`)

---

## 1. Peta Penyelarasan Rekaman (Cross-Check 4 File Audio)

Keempat file berasal dari **satu sesi bimbingan yang sama persis**. Tiga file `.m4a` merupakan potongan rekaman dari sudut/perangkat berbeda yang memperjelas beberapa kalimat di tengah dan akhir sesi:

| File Audio | Durasi | Posisi pada Rekaman Utama (`P3`) | Kontribusi Verifikasi |
| :--- | :---: | :---: | :--- |
| `P3 mp pep pa yakin.wav` | `24:41` | `00:00 – 24:41` (Utuh) | Rekaman penuh dari pembukaan, bimbingan *baseline*, jeda diskusi internal, hingga penutupan desain eksperimen. |
| `MP_01.m4a` | `05:45` | `10:44 – 16:25` | Memperjelas penjelasan *100 universe*, *"peranan bilangan random"*, analogi pulau SMA vs SMK, dan diskusi internal mahasiswa tentang tabel rekap `PFNE 1`. |
| `MP_02.m4a` | `02:19` | `19:56 – 22:15` | Memperjelas alur simulasi 50 kali → perlakuan/intervensi → perbandingan skenario eksperimen, serta kalimat mahasiswa *"Oh, belum sampai situ berarti"*. |
| `MP_03.m4a` | `00:07` | `22:18 – 22:25` | Potongan singkat saat analogi perbandingan *Gen Z vs Milenial*. |

---

## 2. Analisis Mendalam Arahan Pak Yakin untuk Riset Anda

### A. Koreksi Kritis (Masalah Utama Saat Bimbingan)
1. **Keluar jalur dari pertanyaan inti judul:** Di awal bimbingan (`03:05–03:58`), tim menjawab bahwa hasil akhir iterasi adalah *dataset untuk dilatih ke Machine Learning*. Pak Yakin langsung mengembalikan fokus ke judul riset (**Prediksi Probabilitas Keterlambatan Proyek Multi Sumber Daya Terbatas**): yang dicari bukan sekadar dataset mentah, melainkan **probabilitas keterlambatan** pada berbagai skenario.
2. **Baru ada *baseline*, belum ada perlakuan/intervensi:** Tim sudah menjalankan simulasi 50 iterasi pada subproyek `FNE 1` / `PFNE 1` (*baseline* 131 hari, `P telat < 5%`, galat baku), tetapi **belum memiliki skenario perlakuan (intervensi) yang berbeda-beda**—semua masih diasumsikan sumber daya tetap/sama (`05:18`, `15:21–15:55`, `19:21–19:31`).

### B. Kerangka Alur Eksperimen yang Diminta Pak Yakin

```mermaid
flowchart TD
    A["1. Patokan Utama: Jadwal Rencana (Baseline Schedule)"] --> B["2. Simulasi Baseline (Tanpa Intervensi / Perlakuan)"]
    B --> C["Jalankan Berulang (50 atau 100 Iterasi / Universe)"]
    C --> D["3. Evaluasi Metrik Baseline:<br/>- % Tepat Waktu vs % Terlambat (Probabilitas)<br/>- Tingkat/Keparahan Keterlambatan (hari)<br/>- Rentang Batas Bawah s.d. Batas Atas<br/>- Rentang Paling Sering Muncul (Modus)"]
    D --> E["4. Rancang Skenario Eksperimen (Perlakuan / Intervensi)<br/>Pola Pengaruh Variabel Bebas (X) terhadap Variabel Terikat (Y)"]
    E --> F["Jalankan Simulasi Berulang (50/100 Iterasi) per Skenario X"]
    F --> G["5. Bandingkan Hasil Baseline vs Setiap Skenario<br/>Prediksi Probabilitas Keterlambatan per Situasi"]
```

### C. Lima Poin Metodologis Kunci yang Harus Diterapkan
1. **Jadwal sebagai Patokan Utama (*Benchmark*):**
   - Tentukan durasi jadwal rencana awal per subproyek/proyek (misalnya rencana 110 hari atau 131 hari). Angka ini adalah batas acuan apakah suatu iterasi simulasi dinilai **tepat waktu** atau **terlambat (molor)**.
2. **Alasan Simulasi Berulang (50–100 Iterasi / *Universe*):**
   - Karena menggunakan **bilangan acak (*random*)**, 1 kali simulasi belum merepresentasikan generalisasi (`11:12`). Pengulangan 50 atau 100 kali menghasilkan distribusi hasil penyelesaian (misal ada yang selesai 90 hari, 100 hari, 115 hari, 120 hari, 130 hari).
3. **Metrik Output yang Wajib Ditampilkan pada *Baseline* dan Setiap Skenario (`04:25–05:05`, `06:27–07:50`, `13:24–14:12`, `20:00–20:20`):**
   - **Jumlah & persentase tepat waktu vs terlambat** (*probabilitas keterlambatan*).
   - **Tingkat / keparahan keterlambatan** (berapa hari melenceng dari jadwal rencana: telat 1 hari, 2 hari, 10 hari, dst.).
   - **Rentang waktu penyelesaian** (batas bawah / minimum hari sampai batas atas / maksimum hari).
   - **Rentang paling sering muncul** (konsentrasi/modus distribusi durasi penyelesaian).
4. **Makna Intervensi / Perlakuan = Skenario Eksperimen (`12:11–13:21`, `20:22–21:36`, `23:51–24:24`):**
   - Intervensi adalah **perlakuan pada semesta simulasi**, mengikuti pola kausal **pengaruh $X$ (variabel bebas / input yang disetel karakteristiknya) terhadap $Y$ (variabel terikat / probabilitas keterlambatan)**.
   - Sumber penentuan perlakuan harus merujuk kembali ke **deskripsi judul/penelitian** (*multi sumber daya terbatas* — misalnya variasi keterbatasan/alokasi sumber daya, penambahan/pengurangan resource, prioritas penjadwalan, atau gangguan/risiko tertentu).
   - Seperti analogi Pak Yakin (*100 perintis vs 100 pewaris*, *100 anak SMA vs 100 anak SMK*, *Gen Z vs Milenial*, *Tentara vs Gamer menghadapi zombie*): setiap skenario memiliki **setelan parameter/karakteristik input ($X$) yang berbeda**, lalu disimulasikan berulang kali untuk melihat perbandingan hasil akhirnya.
5. **Output Akhir Riset (`20:40–21:36`, `24:13–24:24`):**
   - Menyajikan **perbandingan** antara kondisi *baseline* dan setiap skenario eksperimen:
     > *"Kalau situasinya (skenario A) seperti ini, probabilitas keterlambatannya sekian %. Kalau situasinya (skenario B) seperti ini, probabilitas keterlambatannya sekian %."*

### D. Checklist Tindak Lanjut untuk Pertemuan Berikutnya
- [ ] Siapkan tampilan **hasil simulasi *baseline*** (tanpa intervensi) yang jelas untuk setiap subproyek: jadwal rencana (hari), hasil 50/100 iterasi, % tepat waktu vs % terlambat, keparahan keterlambatan (hari), rentang min–maks, dan rentang paling sering muncul.
- [ ] Buka kembali **deskripsi penelitian/judul** untuk mendaftar secara eksplisit **variabel bebas ($X$)** (perlakuan/intervensi sumber daya terbatas) dan **variabel terikat ($Y$)** (probabilitas & tingkat keterlambatan).
- [ ] Susun minimal beberapa **skenario eksperimen** (Baseline vs Skenario Perlakuan 1, 2, dst.) dengan perubahan parameter $X$ yang terukur.
- [ ] Jalankan simulasi berulang (konsisten 50 atau 100 iterasi) untuk setiap skenario, lalu buat **tabel perbandingan akhir** antar-skenario.

---

## 3. Transkrip Lengkap 100% Verbatim (`00:00 – 24:41`)

> [!NOTE]
> Timestamp mengacu pada rekaman utama (`P3 mp pep pa yakin.wav`). Bagian yang diperjelas dari rekaman pendukung (`MP_01.m4a`, `MP_02.m4a`, `MP_03.m4a`) telah diverifikasi dan disatukan tanpa menghilangkan satu kalimat pun.

---

### Segmen 1: Pembukaan & Klarifikasi Output Awal (`00:00 – 05:10`)

**[00:00 – 00:20]** *(Suara aktivitas di ruangan, membuka laptop/dokumen, gumaman pelan)*

**[00:06]**  
**Mahasiswa 1:** Langsung buka...  
**Mahasiswa 2:** Hm? Di sini.  
**Mahasiswa 1:** Ya, nanti kita tunjukkan aja kalau... *(pelan)*

**[00:18]** *(Suara batuk/dehem)*

**[00:21]**  
**Pak Yakin:** Opo iki?  
**Mahasiswa 1:** Probabilitas keterlambatan proyek.  
**Pak Yakin:** He-em, terus? Probabilitas keterlambatan...  
**Mahasiswa 1:** Proyek. Ya, memprediksi itu.

**[00:34]**  
**Mahasiswa 1:** Jadi kemarin yang terakhir kali itu...  
**Pak Yakin:** He-eh, terakhir opo? Terakhir...  
**Mahasiswa 1:** Yang iterasi.  
**Mahasiswa 2:** Yang iterasi, Pak. Pakai...  
**Mahasiswa 1:** Yang katanya Bapaknya kan pakai iterasi 100, eh 1.000 kah? 100, 1.000 kali?  
**Mahasiswa 2:** Sekian kali pakai...  
**Mahasiswa 1:** 1.000 kali iterasi menggunakan Monte Carlo itu.  
**Pak Yakin:** Oke, ya terus? Hasile?  
**Mahasiswa 2:** Hasilnya...

**[00:54 – 01:02]** *(Hening sebentar, mahasiswa mencari file di laptop)*

**[01:03]**  
**Pak Yakin:** Setelah diiterasi 100 kali atau diulang 100 kali, hasilnya adalah?  
**Mahasiswa 2:** Hasilnya... yang hasil... Di sini adanya, bentar Pak.

**[01:14 – 01:28]** *(Mahasiswa masih mencari file; terdengar obrolan latar dari meja lain di ruangan)*  
**Mahasiswa 2:** *(pelan)* *Wey, wey, wey, wey, wey.*

**[01:41]**  
**Mahasiswa 2:** *(bergumam sambil melihat layar)* [tidak jelas ~01:41] sumber bilangan acak... *wait*... Risiko, *resource*, aktivitas, parameter, dataset gabungan...  
**Mahasiswa 1:** Cari, *bro*.

**[02:02]**  
**Mahasiswa 2:** *Well, well, well.* Ini gak sih?  
**Mahasiswa 1:** Tuh, dataset digabungin.  
**Mahasiswa 2:** Eh, ini. *Wait.* Telat, keterlambatan hari... Dataset, dataset. Oh iya, berarti di bagian dataset sini.

**[02:25]**  
**Mahasiswa 2:** Nah, ini loh.  
**Mahasiswa 1:** *(pelan)* Ini yang... datanya di mana?  
**Mahasiswa 2:** Iterasi dataset.

**[02:37]**  
**Pak Yakin:** Hasile opo? Sing di... dihasilne...  
**Mahasiswa 1:** Ini loh, Pak.  
**Pak Yakin:** Hm?

**[02:54]**  
**Mahasiswa 2:** Ini, Pak, hasilnya, Pak.  
**Pak Yakin:** Opo iku?  
**Mahasiswa 2:** Eee, jadi... ada... titik *monitoring*...

**[03:05]**  
**Pak Yakin:** Hasil yang dicari apa? Hasil akhirnya apa, hasil akhirnya?  
**Mahasiswa 2:** *(pelan)* Buat jadi dataset, buat modelnya.  
**Mahasiswa 1:** *(berbisik)* Langsung gitu aja.  
**Pak Yakin:** Hasil akhirnya apa?  
**Mahasiswa 2:** Hasil akhirnya berupa jadi dataset, Pak, untuk dimasukin...  
**Mahasiswa 1:** Dilatihkan ke ML-nya. Kan ini kan, apa namanya ini, diiterasikan itu supaya untuk membedakan sebelum iterasi dan juga setelah iterasi.

**[03:40]**  
**Pak Yakin:** Sik, sik, judulmu opo judulmu?  
**Mahasiswa 1:** *(pelan ke Mahasiswa 2)* Balik ke judul, balik ke judul.  
**Mahasiswa 2:** Iya. Judulnya...  
**Pak Yakin:** Judulmu opo?  
**Mahasiswa 2:** Prediksi...  
**Pak Yakin:** Prediksi...  
**Mahasiswa 2:** Probabilitas...  
**Mahasiswa 1:** Probabilitas keterlambatan proyek multi sumber daya terbatas.  
**Pak Yakin:** ...probabilitas keterlambatan proyek multi sumber daya terbatas. Kan gitu, ya?  
**Mahasiswa 2:** Iya.

**[03:59]**  
**Pak Yakin:** Tuh. Nah, *baseline*-nya apa sekarang? *Baseline*-nya kan jadwal, toh?  
**Mahasiswa 2:** Iya, Pak, jadwal, Pak.  
**Pak Yakin:** Ho-oh, jadwalnya sudah disimulasikan, ya kan?  
**Mahasiswa 2:** Iya.  
**Mahasiswa 1:** Iya.  
**Pak Yakin:** Tuh, 100 kali, kan gitu.  
**Mahasiswa 2:** Iya.  
**Pak Yakin:** Nah, sekarang *baseline*-nya itu hasilnya gimana? Yang belum ada... belum ada intervensi di dalamnya itu, apa, hasile gimana?

**[04:25]**  
**Mahasiswa 2:** Hasil dari... iterasinya?  
**Pak Yakin:** Lha iya, dari 100 kali iterasi itu loh gimana? Hasilnya apa?  
**Mahasiswa 2:** Oh...  
**Pak Yakin:** Kalau di situ adalah keterlambatan, berapa yang terlambat, kan gitu.  
**Mahasiswa 2:** Iya.  
**Pak Yakin:** Nah, terus kemudian... ee, berapa persen yang terlambat. Kemudian tingkat keterlambatannya secara *baseline*...  
**Mahasiswa 2:** Oh, iya. *(pelan)* Gimana...  
**Pak Yakin:** ...apa, ketika *baseline* itu prosentase, atau ee apa ya, ee tingkat keterlambatannya seberapa. Terlambat seharikah, dua harikah, gitu loh. Itu. Kan gitu.

---

### Segmen 2: Subproyek FNE 1, Evaluasi Jadwal Rencana vs Simulasi, & Intermezo (`05:06 – 10:15`)

**[05:06]**  
**Pak Yakin:** Nah, terus kemudian baru nanti ada perlakuan, kan gitu. Ada intervensi di situ. Apa sekarang intervensi? Tuh.

**[05:17]**  
**Mahasiswa:** *(pelan)* Patokan keterlambatan...

**[05:18]**  
**Pak Yakin:** Nah, ini kita asumsikan sumber dayanya tetap, sama semua, kan gitu.  
**Mahasiswa:** Heeh.

**[05:28]**  
**Mahasiswa:** *(mengecek data)* Nilai T per subproyek... subproyek. Eee... subproyek rekap... mmm... Ini. Oh, ini.

**[05:47]**  
**Mahasiswa:** Nah, jadi ini, Pak, dari subproyek yang FNE 1 itu *baseline* per harinya 131 hari, dengan iterasikan kita 50. Nah, itu dihasilkan telatnya kurang dari 5%. Lalu... aduh, aduh, aduh...

**[06:05]**  
**Pak Yakin:** Dari rencana... loh, dari rencana! Rencananya berapa? Dari jadwal rencana, itu berapa hari... selesai, penyelesaiannya berapa hari?  
**Mahasiswa:** Oh, iya.

**[06:20]**  
**Pak Yakin:** Ya kan? Tuh. Terus kemudian diiterasi sampai 50 kali, ya kan?  
**Mahasiswa:** 50.

**[06:27]**  
**Pak Yakin:** Berarti di situ ada apa? Ada... hari simulasi, jumlah hari simulasi. Tuh. Nah, berapa jumlah harinya pada setiap simulasi?  
**Mahasiswa:** Simulasi...  
**Pak Yakin:** Tuh. Yang tepat waktu berapa, yang terlambat berapa? Terus tingkat keterlambatannya berapa? Kan gitu. Ngono loh, Rek.

**[06:57]**  
**Pak Yakin:** Sekarang misalkan ya, subproyek FNE 1. Tuh. Rencananya itu adalah 110 hari, misalkan. Totalnya itu kalau dihitung itu 110 hari harus sudah selesai. Tuh. Terus ketika disimulasikan, ternyata tuh penyelesaiannya adalah berapa? Ada 130 hari, ada 120, ada berapa, 115, gitu ya. Tuh. Kan diulang 50 kali, hasilnya kan macem-macem di situ. Gitu. Terus bisa jadi dia ee 90 hari sudah selesai, 100 hari sudah selesai, gitu.

**[07:44]**  
**Pak Yakin:** Nah, dari... dari tingkat penyelesaian mereka itu gimana, gitu loh. Tuh. Berapa melenceng dari... dari rencana, gitu.

**[07:57]**  
**Pak Yakin:** *(berbicara ke mahasiswa lain yang berdatangan)* Wih, iki tanganmu kabeh, Rek. Lah kok tambah rame ngene.  
**Mahasiswa lain:** Inggih, Pak. *(gumaman)* Niki sing sepuh-sepuh [tidak jelas ~08:04]...  
**Pak Yakin:** Ugal-ugalan arek-arek iki.  
**Mahasiswa lain:** *(tertawa, gumaman pelan)* [tidak jelas ~08:08–08:15] Berbagi sama [tidak jelas ~08:14]...  
**Pak Yakin:** Sesuk ojo ono sing nggoleki aku!  
**Mahasiswa lain:** Loh! Waduh! Benjing badhe mriki kulo.  
**Pak Yakin:** Ojo! Nggoleki aku ora tak teken.  
**Mahasiswa lain:** Aduh! Teng griyo, Pak?  
**Pak Yakin:** Nyango, aku gak nok omah.  
**Mahasiswa lain:** Aduh! *(tertawa)*  
**Pak Yakin:** Pokoke sesuk ojo ono sing nggoleki aku.  
**Mahasiswa lain:** Senin?  
**Pak Yakin:** Yo, Senin gak apa-apa. Boleh. Senin, Senin sudah normal lagi saya. Pokoke minggu iki aku sakjane ora normal. Iki sakjane aku ora... ora... ora nerimo kalian sakjane aku.  
**Mahasiswa lain:** *(tertawa)*  
**Pak Yakin:** Lah aku kok ndadak diterimo gembruwidik [tidak jelas ~08:58] kabeh rene. Hah... Sip.

**[09:05 – 09:14]** *(Jeda, suara bisikan/gumaman pelan mahasiswa di latar belakang)*

**[09:15]**  
**Pak Yakin:** Ayo, gimana? Deh, apa sih, Rek? Kan jare mari ngulang sampek 50 kali, ngono loh.

**[09:25]**  
**Pak Yakin:** Nok nggone YouTube iku loh akeh, Rek, tentang simulasi-simulasi gitu. Aku beberapa kali nonton videone itu. Simulasi di sebuah pulau, 100 orang. Tuh. Wah, nanti gimana akhirnya? Disimulasikan, hari pertama, hari kedua... Iku nggawe *software* opo ya, Rek? Aduh, sakjane pingin dolinan ngono, asik kayaknya. Gitu.

**[09:56 – 10:15]** *(Jeda, suara ketukan dan gumaman pelan mahasiswa)*

---

### Segmen 3: 100 *Universe*, Simulasi *Baseline*, & Konsep Intervensi (`10:16 – 15:02`)
*(Terverifikasi bersama `MP_01.m4a` mulai `[10:44]`)*

**[10:16]**  
**Pak Yakin:** Ah, terus setelah disimulasikan, jalan sekali simulasi, kelihatan hasilnya. Terus diulang gitu sampai 100 kali. Dari 100 kali itu ternyata, tuh dengan situasi seperti ini nanti sekian persen begini, sekian persen begini. Nah, gitu. Ngono lho, Rek! Waduh...

**[10:36]**  
**Mahasiswa (berbisik):** [tidak jelas ~10:36] ... baris deh... itu hasil garis tengah... [tidak jelas ~10:42]

**[10:44]** *(Awal `MP_01.m4a`)*  
**Pak Yakin:** Terus nanti yang sebelahnya, di situasi yang di sebelahnya, di pulau sebelahnya itu, itu nanti hasilnya dari 100 kali... 100 *universe* ya, gitu lho.  
**Mahasiswa (pelan):** [tidak jelas ~10:56] ... 13 persen...  
**Pak Yakin:** Tuh, 100 *universe*, 100 semesta yang... 100 semesta yang disimulasikan itu, itu...  
**Mahasiswa (berbisik):** Kamu paham enggak? / Hm?  
**Pak Yakin:** ...sekian persen berakhir segini, sekian persen begini. Ah, itu ada di situ.  
**Mahasiswa (berbisik):** Intinya menanyakan keterlambatannya bisa atau tidak...  
**Pak Yakin:** Tuh. Nah, itu adalah karakter / peranan bilangan *random*, kan gitu lho. Jadi sekali simulasi itu belum me- me- belum meng- merepresentasikan generalisasinya, gitu.

**[11:27]**  
**Mahasiswa:** Berarti kan dari, ya... iterasinya itu tadi... Eh, salah maksudnya simulasi yang hari tadi...  
**Pak Yakin:** Hm.  
**Mahasiswa:** ...jadi keluar, eh, hasilnya sekian keterlambatannya berapa, terus begini-begini itunya, Pak?

**[11:41]**  
**Pak Yakin:** He'em. Lah acuan utamanya opo? Acuan utamanya kan opo? Acuan utamanya adalah jadwal, kan gitu. Jadwal itu dia patokan utamanya.  
**Mahasiswa:** Hm.  
**Pak Yakin:** Patokan utama bahwa dia itu nanti ya nggak akan terlambat, ya situ patokannya. Tuh, terus disimulasikan, kan gitu. Simulasi *baseline* namanya. Tuh, tanpa adanya intervensi. Tuh.

**[12:08]**  
**Mahasiswa (berbisik):** Intervensi itu apa?  
**Mahasiswa:** Intervensi itu berarti bagian apanya, Pak?

**[12:13]**  
**Pak Yakin:** Intervensi itu kan perlakuan. Perlakuan pada... pada semestanya dia, gitu. Tuh. Nah sekarang perlakuannya apa, gitu. Kayak misale sekarang ada 100 orang apa... ada kan 100 orang anak SMA, terus ada 100 orang anak SMK. Tuh. Nanti akhirnya gimana, gitu? Mereka hidup di pulau, di satu pulau, kemudian dikasih logistik untuk beberapa hari ke depan.  
**Mahasiswa:** Hm.  
**Pak Yakin:** Tuh, terus kemudian dikasih apa macam-macam lah ada perbekalan untuk beberapa hari. Tuh, terus kemudian disimulasikan. Misalkan terus kemudian disimulasikan sampai berapa? 10 tahun. Ah, nanti 10... pada 10 tahun ke depan hasilnya seperti apa? Nah itu. Tuh. Jadi kita meneliti perbedaan dari apa, dari anak SMA sama anak SMK kalau mereka dilepas di satu pulau untuk hidup di sana itu gimana hasilnya. Gitu. Nah ini juga gitu, gitu lho.

**[13:22]**  
**Mahasiswa (berbisik):** Jadi kalau misalkan...  
**Pak Yakin:** Tuh, satu jadwal itu gimana kalau disimulasikan?  
**Mahasiswa (berbisik):** Anggaplah ini...  
**Pak Yakin:** Simulasi berapa kali? 50, oke lah 50, gitu.  
**Mahasiswa (berbisik):** ...pas menyimulasikan...  
**Pak Yakin:** Terus kemudian dari 50 itu, atau...  
**Mahasiswa (berbisik):** Lalu ini berarti istilahnya...  
**Pak Yakin:** ...100 kali lah boleh, 100 kali supaya enak ya. Tuh. Tuh, terus kemudian berapa... berapa yang terlambat, tingkat keterlambatannya berapa, kan gitu. Seberapa parah tingkat keterlambatannya kalau memang itu terlambat, kan gitu. Tuh. Atau apa? Waktu penyelesaiannya antara berapa sampai berapa, berapa hari gitu ya. Batas bawah berapa, batas atas berapa, kan gitu. Tuh, yang sering dia ada di mana, di... di rentang berapa, kan gitu.  
**Mahasiswa:** Mmm...  
**Pak Yakin:** Gitu.  
**Mahasiswa:** Nggih.  
**Pak Yakin:** Begitu, begitu...

**[14:13 – 14:37]** *(Jeda; gumaman pelan mahasiswa sambil melihat dokumen/layar)*

**[14:38]**  
**Pak Yakin:** Begitu, begitu...

**[14:42]** *(Suara helaan napas; mahasiswa mulai berdiskusi pelan satu sama lain)*  
**Mahasiswa 1 (pelan):** [tidak jelas ~14:43] ... aku belum dapat...  
**Mahasiswa 2 (pelan):** Tapi belum habis ya itu?  
**Mahasiswa 1 (pelan):** Enggak, enggak, ada aja, ada.  
**Mahasiswa 2 (pelan):** Kalau nggak salah itu gini, sepahamanku ya, kalau dari punyamu ini, yang ringkasan mana tadi ya? Mana tadi ringkasan? Yang gabungan itu... yang gabungannya lengkap...  
**Mahasiswa 1 (pelan):** Rekap?  
**Mahasiswa 2 (pelan):** Yang di rekap... ya ini lengkap. Nah.

---

### Segmen 4: Diskusi Internal Mahasiswa, Analogi Perintis vs Pewaris, & Klarifikasi *Baseline* (`15:02 – 20:00`)
*(Terverifikasi bersama `MP_01.m4a` hingga `[16:25]` dan `MP_02.m4a` mulai `[19:56]`)*

**[15:02]**  
**Mahasiswa 2:** Seharusnya ini tuh sudah hasilnya. Kalau menurut sepahamanku ya dari Bapaknya itu, kan tadi PFNE 1.  
**Mahasiswa 1:** Heeh.  
**Mahasiswa 2:** Nah, dengan *baseline*-nya tadi 131 hari.  
**Mahasiswa 1:** Heeh.  
**Mahasiswa 2:** Iterasi, berarti simulasinya 50 kali.  
**Mahasiswa 1:** Heeh.  
**Mahasiswa 2:** Lalu, hasilnya, ini sudah hasilnya: P telat lebih kecil 5%—  
**Mahasiswa 1:** Kurang dari 5%.  
**Mahasiswa 2:** —dan juga galat bakunya ini sudah hasilnya. Tapi yang di perlakuan-perlakuannya itu, itu yang mana gitu?  
**Mahasiswa 1:** Oh...  
**Mahasiswa 2:** Dan itu yang aku nggak tahu di tempat ini. Kamu taruh di mana nggak tahu aku, perlakuan-perlakuannya per tempatnya yang mana.  
**Mahasiswa 1:** Kalau perlakuan nggak ada.  
**Mahasiswa 2:** Ada!  
**Mahasiswa 1:** Lah?  
**Mahasiswa 2:** Seharusnya ada.  
**Mahasiswa 1:** *Wait, wait, wait.*  
**Mahasiswa 2:** Ini kan... seperti nanti di apa namanya... PFNE 1 ini perlakuannya seperti apa dan bagaimana.  
**Mahasiswa 1:** PFNE 1...

**[15:58 – 16:18]** *(Suasana kelas, suara latar belakang percakapan lain, mahasiswa mengecek dokumen/layar)*

**[16:19]**  
**Mahasiswa 2:** Hampir nangkap sih aku. *(Akhir `MP_01.m4a`)*

**[16:21 – 16:42]** *(Suasana kelas, suara latar belakang percakapan lain)*

**[16:43]**  
**Mahasiswa 1:** Eh, [tidak jelas ~16:43] nge-cek.  
**Mahasiswa 2:** Coba aku megang.

**[16:51 – 17:15]** *(Suasana kelas, mahasiswa membuka file)*

**[17:16]**  
**Mahasiswa 1:** *Spreadsheet*.

**[17:18 – 17:54]** *(Suasana kelas, suara latar belakang tidak jelas)*

**[17:55]**  
**Pak Yakin:** Seratus perintis *VS* seratus pewaris, hidup dua puluh tahun. Siapa paling kaya? Nah...  
**Mahasiswa:** Pewaris.  
**Pak Yakin:** Itu disimulasikan nanti. Nah. Kelihatan. Terus kemudian setelah sekali simulasi, ceritanya sudah ketahuan, *baseline*-nya sudah ketahuan, nah, terus kemudian di... apa? Diulang seratus kali. Nah, dari seratus kali perulangan, sekian persen perintis menang, misalkan gitu. Sekian persen pewaris menang. Haha, gitu loh rek, ah! Tuh, kayak ngono loh. Wong ning YouTube loh akeh, ngono iku. Kalian nontone TikTok sih. Gak ono ning TikTok ngono iku.  
**Mahasiswa (lain):** Di TikTok juga ada, Pak.  
**Mahasiswa:** Ada.  
**Mahasiswa 2:** Aku nggak tahu TikTok.  
**Mahasiswa (lain):** [tidak jelas ~18:43] sambil saya garis...  
**Pak Yakin:** Heeh.

**[18:46 – 19:02]** *(Suasana kelas, suara latar belakang)*

**[19:03]**  
**Mahasiswa 1:** Gimana nih bilangnya? Kita belum ada.  
**Mahasiswa 2:** Ya udah, dianukan dulu, biar nanti...  
**Mahasiswa 1:** Terus gimana?  
**Mahasiswa 2:** Ya udah, maju lagi. Selesai-selesai dulu.  
**Mahasiswa 1:** Belum ada, gimana?  
**Mahasiswa 2:** Oh iya ya. Biar ditambah dulu, Pak, nanti sama saya, Pak.

**[19:21]**  
**Mahasiswa 1:** Gini, Pak. Jadi kan ini sudah simulasikan sampai 50 itu.  
**Pak Yakin:** Iya.  
**Mahasiswa 1:** Tapi perlakuan per ininya belum—  
**Mahasiswa 2:** Intervensinya—  
**Mahasiswa 1:** —intervensinya belum berbeda-beda gitu. Jadi masih sama semua.  
**Pak Yakin:** Makanya gini loh, wis yang *baseline* dulu coba tunjukin ke saya yang *baseline*. Kan gitu.  
**Mahasiswa 1:** *Baseline*-nya itu yang per hari itu ya, Pak?  
**Pak Yakin:** Kan tadi sudah tak bilang. Itu patokan utamanya itu adalah jadwal, ya kan?  
**Mahasiswa 1:** Oke, jadwal.  
**Pak Yakin:** Terus kemudian *baseline* itu, jadwal itu disimulasikan tanpa adanya perlakuan. Gitu loh. *(Awal `MP_02.m4a`)* Disimulasikan. Disimulasikan berapa kali? Kalau misalkan kalian maunya pakai 50 kali? Silakan 50 kali.

---

### Segmen 5: Skenario Eksperimen, Analogi Komparatif, & Pola $X \rightarrow Y$ (`20:03 – 24:41`)
*(Terverifikasi bersama `MP_02.m4a` hingga `[22:15]` dan `MP_03.m4a` pada `[22:18–22:25]`)*

**[20:03]**  
**Mahasiswa:** Iya.  
**Pak Yakin:** Nah, dari 50 kali itu gimana hasilnya? Gitu lho. Yang tepat waktu berapa, yang molor berapa, gitu lho. Tuh, jadi berapa persen yang tepat waktu, berapa persen yang molor. Kan gitu. Terus habis itu baru kemudian dikasih apa? Dikasih perlakuan.  
**Mahasiswa:** Perlakuan.  
**Pak Yakin:** Nah, perlakuane opo? Lihat lagi di... deskripsi judul...  
**Mahasiswa:** Penelitian.  
**Pak Yakin:** ...iya, deskripsi penelitian itu.  
**Mahasiswa:** Oh, belum sampai situ berarti. Balik lagi ke situ. Iya, iya. Lalu...  
**Pak Yakin:** Gitu. Nah, perlakuannya apa, skenario eksperimennya gimana, gitu lho. Tuh.

**[20:40]**  
**Mahasiswa:** Berarti kalau sudah jadi hasilnya, ini yang apa, hasil simulasi iterasi dan satunya yang sudah berdasarkan apa namanya tadi, perlakuan-perlakuan.  
**Pak Yakin:** Ada... ada perlakuannya.  
**Mahasiswa:** Berarti nanti kita bandingkan lagi ya, Pak?  
**Pak Yakin:** Betul itu.  
**Mahasiswa:** Lalu setelah itu baru di tahap desain eksperimen bagian akhirnya kita selis—bukan selisihan, gimana ya? Perbandingan dan memberikan hasil yang mana yang lebih...  
**Pak Yakin:** Betul itu. Kan pengaruh nanti, pengaruhnya apa? Pengaruh dari... opo? Judulmu opo mau ayo?  
**Mahasiswa:** Probabilitas keter—... Prediksi probabilitas keterlambatan...  
**Pak Yakin:** Prediksi probabilitas, ha itu.  
**Mahasiswa:** Oh, iya, iya.  
**Pak Yakin:** Jadi berapa probabilitas keterlambatannya? Jadi kalau... kalau situasinya seperti ini, maka probabilitas keterlambatannya sekian. Kalau situasinya seperti ini, probabilitasnya begini/segini. Gitu. Lah, situasi itu adalah skenarionya, skenario eksperimen, gitu lho. Gitu.  
**Mahasiswa:** Baru paham, Pak. *(tertawa)*

**[21:41]**  
**Pak Yakin:** Saya juga baru... ya sekitar semingguan terakhir lah baru... baru ketemu—nemu video kayak gini di YouTube. Tuh, ya macam gini: "100 per—100 perintis *VS*—*versus* 100 pewaris, hidup 20 tahun, siapa yang paling kaya?" Wah, macam gitu. Tuh, ya terus kayak tadi itu: "100 anak SMA *versus* 100 anak SMK, hidup 20 tahun, siapa yang *survive*?" Gitu. *(Akhir `MP_02.m4a`)*

**[22:15]**  
**Pak Yakin:** Terus apa lagi? Bandingkan antara Gen Z sama...  
**Mahasiswa:** *(Awal `MP_03.m4a`)* Milenial.  
**Pak Yakin:** ...Milenial. Nah, itu. Kalau Gen Z nanti selama... sama 20 tahun gimana? *(Akhir `MP_03.m4a`)* Kota yang paling berkembang yang mana? Nah, gitu. Mereka suruh bangun kota di situ. Hmm. Macam-macam! Anak pramuka sama... anak opo ada itu. Tentara sama *gamer*. Tuh. Disuruh... disuruh ngadepin *zombie*. Nah...  
**Mahasiswa:** Mana yang lebih menang? Tentara lah. *(tertawa)*  
**Pak Yakin:** Lha iya! *(tertawa)* Gitu. Tentara sama *gamer* suruh ngadepin *zombie*, siapa yang lebih—yang paling *survive*?  
**Mahasiswa:** Tentara.  
**Pak Yakin:** Ya belum tentu.  
**Mahasiswa:** Oke, Pak.  
**Pak Yakin:** Tentara memang punya fisik yang kuat, tapi mereka ribut. Apa ya, mereka dibuat berisik gitu lho anune... cara... cara kerjanya itu. Nah, gitu. Tapi kalau *gamer*, mereka buat senyap, gitu. Tapi tentara punya disiplin, *gamer* nggak punya. Jadinya gitu sih. Tuh, itu skenario di... di simulasinya kayak gitu.

**[23:32]**  
**Pak Yakin:** Akeh, golekono nang nggone anu, nang nggone YouTube iku akeh model gitu.

**[23:41]**  
**Mahasiswa:** Oke, Pak. Jadi saya anukan... kasih... dikerjakan lagi, perbaiki lagi. Makasih, Pak.  
**Pak Yakin:** Oke.

**[23:51]**  
**Pak Yakin:** Terus nanti kalau apa ya, kalau... bikin skenario eksperimen itu...  
**Mahasiswa:** Iya.  
**Pak Yakin:** ...polanya itu pengaruh X terhadap Y. X itu adalah inputnya itu. Inputnya nanti karakteristiknya seperti apa, kalian setel di situ. Gitu. Kan ada variabel toh itu? Variabel, ada variabel terikat sama bebas.  
**Mahasiswa:** Bebas.  
**Pak Yakin:** Nah, variabel bebase sing disetel. Mau seperti apa variabel bebasnya, gitu.  
**Mahasiswa:** Untuk menjadi perbandingannya.  
**Pak Yakin:** Lha iya, nanti dibandingkan. Di akhir mesti dibandingkan itu. Gitu lho.  
**Mahasiswa:** Nggih.

**[24:25]**  
**Mahasiswa 1:** *(berdiskusi dengan teman)* Pokoknya seharga skuter [tidak jelas ~24:26]...  
**Pak Yakin:** *(berbicara ke mahasiswa lain)* Wis, siapa yang... [tidak jelas ~24:28]  
**Mahasiswa 2:** Sebelumnya kita... karena kita simulasinya tanpa ada...  
**Mahasiswa 1:** Iya.  
**Mahasiswa 2:** ...intervensi.  
**Mahasiswa 1:** Coba minta transkrip—diberhentikan.  
**Mahasiswa 2:** Sabar Mas, sabar Mas, sabar Mas. Sabar Mas. *(Rekaman berakhir)*
