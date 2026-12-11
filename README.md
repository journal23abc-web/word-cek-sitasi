# Template Paste — Add-in Word

Tempel isi artikel per bagian (Introduction, Method, Results and Discussion, Conclusion, References, …), lalu add-in menyesuaikan formatnya dengan template jurnal secara otomatis:

- **Templating** (menu paling atas): buka naskah penulis di Word, lalu add-in **membaca dokumen yang sedang terbuka** (tanpa upload), **memeriksa kelengkapannya**, dan membuat **dokumen Word baru berformat template** (saat ini **JEPSI** dan **IJOBER**). Naskah asli tidak diubah. Yang dicek: judul, penulis, afiliasi/instansi, e-mail korespondensi, abstrak, keywords, serta bagian INTRODUCTION, METHOD, RESULTS AND DISCUSSION, CONCLUSION, AUTHOR CONTRIBUTION STATEMENT, AI DISCLOSURE STATEMENT, dan REFERENCES. Isian yang ditemukan bisa diubah; yang tidak ada bisa diisi manual (daftar penulis & instansi yang ditempel dipisah otomatis); bila tetap kosong, dipakai **data contoh**. Data redaksi (riwayat artikel, volume/nomor, halaman, DOI) tidak dicek: dipakai bila ada di naskah, selebihnya data contoh. *To cite this article* disusun otomatis (APA 7) dari penulis dan judul
- **Tempel & Rapikan** (menu kedua) berisi tiga langkah berurutan: **1. Tempel seluruh artikel**, **2. Rapikan seluruh dokumen**, **3. Tempel & rapikan per bagian**
- **Tempel seluruh artikel**: salin seluruh naskah sekali (Ctrl+A, Ctrl+C), tempel sekali, dan isinya otomatis dipecah ke ABSTRACT, INTRODUCTION, METHOD, … REFERENCES menurut judul bagian (Heading 1, huruf KAPITAL; boleh bernomor seperti "1. INTRODUCTION" atau "IV. METHOD"). Judul, penulis, dan afiliasi di awal naskah dilewati; tabel halaman depan (Article info | Abstract) dibaca; RESULTS dan DISCUSSION yang terpisah digabung ke RESULTS AND DISCUSSION sebagai sub-heading; judul KAPITAL lain di badan artikel (mis. LITERATURE REVIEW) dijadikan sub-heading, sedangkan bagian penutup yang tidak ada di template (Conflict of Interest, Funding, Appendix, …) dilewati. Hasilnya bisa diperiksa dan diubah di kartu per bagian (langkah 3) sebelum disisipkan
- **Font, ukuran, perataan, spasi sebelum/sesudah, spasi baris** untuk tiap jenis paragraf
- **Deteksi sub-heading otomatis** (kalimat pendek tanpa titik, teks bold, heading dari Google Docs/ChatGPT, heading bernomor seperti `2.1`) → dibuat bold sesuai template. Di Results and Discussion, *Results* dan *Discussion* jadi tingkat 2, sub-judul di bawahnya tingkat 3
- **Referensi**: hanging indent sesuai template, gaya **APA** atau **IEEE bernomor** ([1] …). Italic otomatis (APA: nama jurnal + volume / judul buku; IEEE: nama jurnal / judul buku) bila tempelan tidak membawa italic, DOI jadi hyperlink (APA) atau dibiarkan "doi: …" (IEEE), baris terputus dari PDF disambung
- **Caption** (`Table 1.` / `Figure 1.` → label bold, judul normal; caption gaya APA dua baris "Figure 1" + judul italic otomatis digabung, dan italic pada judul caption dihilangkan), **Note.**, dan **tabel** yang ditempel (garis gaya APA, font 10 pt)
- **Menambah, bukan mengganti**: isi masuk di bawah konten yang sudah ada pada bagian itu. Bila judul bagian belum ada, judulnya dibuat di urutan yang benar
- **Abstrak**: kartu ABSTRACT mengganti teks di kotak abstrak (bukan menambah). Abstrak terstruktur (*Purpose – / Methodology – / Findings – …*) dikenali otomatis dari tempelan (juga *Design/methodology/approach:*, *Tujuan:*, dll.); labelnya dibuat **bold** dan pemisahnya diseragamkan sesuai template. Abstrak satu paragraf diformat sesuai ukuran dan perataan template. Baris *Keywords* di tempelan dilewati. Abstrak lama bisa dikembalikan, dan jumlah kata dibandingkan dengan batas abstrak jurnal
- **Cek kesesuaian** (tab **Cek**): mencocokkan *To cite this article*, baik di badan dokumen, tabel, maupun footer, dengan artikelnya. Yang dicek: penulis (nama, urutan, inisial), judul, nama jurnal, volume/nomor, tahun, halaman (dibandingkan dengan nomor halaman awal dokumen), DOI (format, kelengkapan, kecocokan vX iY dan DOI di header), serta tanda baca (titik ganda, spasi ganda, placeholder). Juga memeriksa **article history**: tanggal terbaca dan valid, urutan Received ≤ Revised ≤ Accepted, dan jarak Received → Accepted **maks. 3 bulan** (bisa diubah per jurnal), tidak melewati bulan terbit, serta tanggal di masa depan. Selain itu memeriksa header/footer (placeholder "Author", "Title…", "XXXX"; running head penulis dan judul; nama jurnal) dan batas kata
- **Hapus isi bagian**: kosongkan seluruh isi satu bagian di dokumen (atau semua bagian sekaligus) dengan judul bagian tetap ada, misalnya untuk mengganti Introduction dengan versi baru. Ada konfirmasi dan tombol **Kembalikan isi yang dihapus** (selama panel masih terbuka), dan Ctrl+Z tetap bisa dipakai
- **Rapikan seluruh dokumen** (langkah 2 di menu Tempel & Rapikan): rapikan semua bagian di dokumen sekaligus, dengan ringkasan per bagian. Untuk **VOICE** juga: judul artikel dan garis ungu di atasnya, header & footer (halaman 1 dan 2 dst.), abstrak dirapikan (latar ungu muda, label *Purpose – …* bold, teks hitam 10 pt), judul KAPITAL lain di dalam Introduction–Discussion dijadikan sub-heading, dan baris kosong sebelum judul bagian dilengkapi
- **Referensi ganda dihapus** saat Rapikan di bagian References: dikenali dari teks yang sama (walau beda huruf besar/tanda baca/DOI vs tanpa DOI), DOI yang sama, atau penulis pertama + tahun sama dengan isi ≥ 85% mirip. Yang dipertahankan versi yang lebih lengkap (ber-DOI). Pada gaya **IEEE bernomor**, yang pertama dipertahankan, nomor referensi diurutkan ulang, dan **sitasi [n] di badan artikel (termasuk tabel) ikut disesuaikan**, misalnya [1], [3] → [1] dan [2]–[4] → [1]–[3]
- **Rapikan isi yang ada**: terapkan format template ke paragraf yang sudah terlanjur ditempel manual (italic tidak diubah), **termasuk tabel** di bagian itu: garis vertikal dihapus, garis gaya APA (atas, bawah judul kolom, bawah tabel), font & ukuran tabel, judul kolom bold, perataan sel. Baris rumus yang masih berupa teks juga diubah menjadi persamaan Word
- **Kutipan langsung** (mis. kutipan wawancara “…” Guru, S1) dikenali dan diformat sesuai APA 7 (lihat di bawah)
- **Rumus / persamaan** (tab **Rumus**): membuat, menyalin, dan menempel rumus sebagai **persamaan Word asli** (bisa diedit dengan Equation Editor), lengkap dengan nomor (1), (2) rata kanan. Lihat bagian *Rumus* di bawah
- **Hitung kata** per bagian dan total terhadap batas jurnal (aturan bisa diatur per jurnal), plus abstrak
- **Profil template**: semua angka bisa diubah, dan profil bisa diduplikat untuk jurnal lain (ekspor/impor JSON)

**Kutipan langsung / wawancara mengikuti APA 7** (Publication Manual 8.27 & 8.36), bawaan untuk semua jurnal dan bisa diubah per jurnal di Template → Kutipan:
- **≥ 40 kata** → blok menjorok **1,27 cm**, **tanpa tanda kutip**, **tidak italic**; identitas partisipan **dalam kurung setelah tanda baca akhir**, misalnya *… improve things going forward. (Internal Audit Practitioner, subsidiary company, translated from Bahasa Indonesia)*.
- **< 40 kata** → APA menulisnya di dalam kalimat dengan tanda kutip. Add-in tetap menampilkannya sebagai paragraf terpisah, tetapi **tanda kutipnya dipertahankan**: “…” (Peran, kode).
- Atribusi yang ditulis di **baris terpisah** atau **menempel setelah tanda kutip** (“…” Teacher, S1) otomatis dipindahkan ke dalam kurung di akhir kutipan. **Rapikan** juga membetulkan kutipan yang sudah ada di dokumen.

**Rumus / persamaan** (tab **Rumus** di menu kanan):
- **Ketik atau tempel** rumus dalam bentuk apa pun: LaTeX (`\frac{a}{b}`, `\beta_0`), teks biasa (`Y = β0 + β1X1 + ε`, `n = N/(1+Ne²)`), atau **salin langsung** dari Word, ChatGPT, Wikipedia, dan situs lain yang memakai KaTeX/MathJax/MathML. Pratinjau muncul langsung.
- **Sisipkan di kursor**: sebagai rumus di baris sendiri (bernomor) atau di dalam kalimat. Nomor bisa diisi manual atau klik **Auto** untuk melanjutkan nomor terakhir di dokumen. Nomor naik otomatis setelah tiap sisipan.
- **Ubah teks terpilih jadi rumus**: blok baris rumus yang masih berupa teks, misalnya `Y = a + bX (1)`, lalu klik. Nomor (1) dipertahankan.
- **Ambil rumus dari dokumen**: klik di dalam rumus Word, lalu klik tombol ini. Rumus muncul sebagai LaTeX dan bisa diedit, disisipkan ulang dengan format template, atau **disalin** sebagai **LaTeX**, **MathML**, atau **teks**. MathML yang disalin bisa langsung ditempel (Ctrl+V) di Word mana pun dan otomatis menjadi persamaan.
- **Pustaka rumus penelitian**: rata-rata, simpangan baku, Z-score, Slovin, Lemeshow, Cronbach's alpha, korelasi Pearson, AVE, CR, uji t, chi-square, Cohen's d, N-Gain, regresi linear berganda, MRA, R², regresi logistik, Fuzzy C-Means, dan jarak Euclidean.
- **Saat menempel isi bagian** (tab Tempel), rumus ikut terbawa sebagai persamaan Word: rumus dari Word (termasuk yang diletakkan di tabel `| rumus | (1) |`), ChatGPT (`\[ … \]`, `$$ … $$`), dan web. Baris rumus berupa teks, seperti `Y = β0 + β1X1 + ε (1)`, juga diubah. Rumus di dalam kalimat menjadi teks biasa dengan subskrip dan superskrip Unicode (R², β₀).
- **Rapikan isi yang ada** juga membetulkan rumus di bagian itu: baris rumus yang masih berupa teks biasa (mis. `Y = β0 + β1X1 + ε (1)`, termasuk subskrip/superskrip dari naskah) diubah menjadi persamaan Word bernomor sesuai template, dan nomor "(1)" yang terpisah di baris berikutnya digabung. Rumus Word yang sudah benar tidak diubah. Rumus berupa **objek MathType/Equation 3.0** atau gambar tidak bisa diubah otomatis; jumlahnya dilaporkan.
- **Penomoran per jurnal** (Template → Rumus / persamaan): *(1) rata kanan* (bawaan; lebar halaman dibaca dari dokumen), *(1) langsung setelah rumus*, *penomoran Word 365 (#)*, atau tanpa nomor.

**Batas kata diatur sendiri per jurnal** di tab **Hitung kata → Aturan hitung kata**: maksimal/minimal kata isi, maksimal kata abstrak, bagian mana yang ikut dihitung (mis. referensi, Author Contribution, AI Disclosure), dan teks tabel. 0 = tidak dibatasi.

---

## 1. Hosting (sekali saja, gratis lewat GitHub Pages)

Add-in Word harus dibuka dari alamat **https**. Cara termudah:

1. Buat repositori baru di GitHub, misalnya `template-paste` (boleh *Public*).
2. Unggah **seluruh isi folder ini** (`manifest.xml`, `README.html`, folder `src/`, `assets/`) ke repositori itu.
3. Buka **Settings → Pages**, lalu pada *Source* pilih **Deploy from a branch**, branch `main`, folder `/ (root)`, dan klik **Save**.
4. Tunggu 1–2 menit. Alamat situs Anda akan seperti `https://NAMAANDA.github.io/template-paste`.
5. Buka `manifest.xml` di Notepad, lalu gunakan **Find & Replace**: ganti semua `https://YOUR-SITE` dengan alamat tadi (tanpa `/` di akhir). Simpan file itu di komputer Anda. (File di GitHub tidak perlu diubah.)

Cek: buka `https://NAMAANDA.github.io/template-paste/src/taskpane.html` di browser. Panel akan tampil dengan tulisan "Mode pratinjau".

## 2. Memasang di Word

### Word di Windows (Microsoft 365 / 2019 / 2021)
1. Buat folder, misalnya `C:\AddinWord`, lalu salin `manifest.xml` ke folder itu.
2. Klik kanan folder → **Properties → Sharing → Share…** → tambahkan diri Anda → **Share**. Catat alamat jaringannya, misalnya `\\NAMA-PC\AddinWord`.
3. Di Word: **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**. Isi *Catalog Url* dengan `\\NAMA-PC\AddinWord`, klik **Add catalog**, centang **Show in Menu**, klik OK, lalu tutup dan buka Word lagi.
4. **Home → Add-ins** (atau **Insert → My Add-ins**) → tab **SHARED FOLDER** → **Template Paste** → **Add**.

### Word di Mac
1. Buka Finder → **Go → Go to Folder…** → `~/Library/Containers/com.microsoft.Word/Data/Documents/wef` (buat folder `wef` bila belum ada).
2. Salin `manifest.xml` ke folder itu, lalu buka ulang Word.
3. **Insert → Add-ins → My Add-ins** → pilih **Template Paste**.

### Word di web (office.com)
**Insert → Add-ins → My Add-ins → Upload My Add-in** → pilih `manifest.xml`.

Setelah terpasang, tombol **Template Paste** muncul di tab **Home**.

---

## 3. Cara pakai

1. Buka naskah template jurnal (yang sudah ada judul INTRODUCTION, METHOD, dst., atau masih kosong pun bisa).
2. Klik **Template Paste** di tab Home, lalu pilih jurnalnya di menu **Jurnal**.
3. **Cara cepat**: di menu **Tempel & Rapikan**, langkah **1. Tempel seluruh artikel**, klik kotak bergaris putus-putus lalu tekan **Ctrl+V** dengan seluruh naskah. Periksa ringkasan per bagian, lalu klik **Sisipkan semua ke dokumen** (atau **Periksa per bagian ↓** untuk mengubah hasil deteksi lebih dulu). Isi selalu ditambahkan di akhir tiap bagian, jadi kosongkan dulu isi lama dengan **Hapus isi semua bagian…** bila dokumen sudah berisi naskah.
   **Per bagian**: di langkah **3. Tempel & rapikan per bagian**, buka kartu bagian (misalnya *INTRODUCTION*), klik kotak bergaris putus-putus, lalu tekan **Ctrl+V**. Anda bisa menempel berkali-kali untuk menambah isi.
4. Periksa pratinjau. Tiap baris punya menu jenis (*Isi / Heading 2 / Heading 3 / Kutipan / Caption / Catatan / Referensi / Lewati*). Ubah bila deteksi keliru.
5. Klik **Sisipkan ke dokumen**, atau **Sisipkan semua bagian** di bawah untuk memasukkan semua sekaligus.
6. Bila hasilnya tidak sesuai, klik **Hapus sisipan terakhir** (atau Ctrl+Z).
7. Untuk **mengganti** isi suatu bagian: klik **Hapus isi bagian ini di dokumen** di kartu bagian itu, lalu tempel isi barunya. Judul bagian tidak ikut terhapus. Perhatikan bahwa *semua* isi di antara judul itu dan judul bagian berikutnya ikut terhapus, termasuk tabel, gambar, dan section break.

**Templating (membuat dokumen berformat template dari naskah)**:
1. Buka naskah penulis di Word (mis. *003_Algorithmic_Social_Insulation_Revised.docx*), lalu klik **Templating** di menu kanan dan pilih template (**JEPSI** atau **IJOBER**). Naskah langsung diperiksa. (Di luar Word, atau untuk naskah lain, klik **pakai file .docx lain…**.)
2. Lihat hasil cek. Label **terdeteksi** = diambil dari naskah, **diisi manual** = Anda ubah/isi, **tidak ada** = akan memakai data contoh.
   - **Penulis & afiliasi**: tiap penulis punya nomor afiliasi (mis. `1` atau `1,2`) dan tanda * untuk penulis korespondensi. Bila tidak terdeteksi, buka **Tempel daftar penulis & instansi**, tempel satu baris per penulis/instansi, lalu klik **Pisahkan nama & instansi**. Nama orang dan instansi dibedakan dari kata seperti *University/Universitas/Department/Faculty/Institute* dan nama negara di akhir baris; angka/superskrip (¹ ²) dan tanda * ikut dibaca.
   - **Bagian yang tidak ada** (mis. AUTHOR CONTRIBUTION STATEMENT): ketik/tempel isinya di kotak yang muncul, atau kosongkan untuk memakai teks contoh (contribution statement memakai nama penulis asli).
   - **Data redaksi** (lipatan paling bawah): Received/Revised/Accepted, volume, nomor, tahun, halaman, DOI, bila sudah diketahui.
3. Klik **Buat dokumen Word**. Dokumen baru terbuka di Word (cadangan: **Unduh .docx**). Ringkasan menyebutkan isian mana yang masih berupa data contoh.

**IJOBER** (mengacu naskah copyedit *Copyediting IJOBER FIX1*, Kurniawan & Leniwati 2026): judul 14 pt, penulis bernomor urut (*Nama\*¹, Nama²*), afiliasi dikelompokkan dengan nomor penulisnya (*¹˒²Universitas …*), *\*e-mail* bertaut, tanggal *(Received: dd.mm.yyyy; Revised: …; Accepted: …)*, abstrak 10 pt, *Keywords* satu baris. Judul bagian bernomor (*1. INTRODUCTION* … *4. CONCLUSIONS AND SUGGESTION*, *REFERENCES*); sub-heading tingkat 2 diberi nomor ulang *2.1, 2.2 …* mengikuti bagiannya (bagian naskah yang digabung, mis. *Results* dan *Discussion*, menjadi *3.1*, *3.2* dengan sub-heading di bawahnya tanpa nomor); isi 11 pt spasi 3/3; tabel 10 pt bergaris atas–bawah; rumus berupa teks rata tengah tebal; kutipan wawancara menjorok 1 cm.

**Tambah jurnal dari file contoh** (untuk jurnal yang tata letaknya sama dengan JEPSI atau IJOBER, tetapi header/footer, logo, nama jurnal, DOI, atau judul bagiannya berbeda — mis. *Social Transformation, Data and Society* yang sekeluarga dengan JEPSI):
1. Di tab **Templating**, buka **+ Tambah jurnal dari file contoh**.
2. Pilih **satu naskah copyedit (final)** jurnal tersebut (.docx), atau pakai dokumen yang sedang terbuka. Tata letak dasar (seperti JEPSI / seperti IJOBER) ditebak otomatis dan bisa diubah.
3. Add-in membaca nama jurnal & awalan DOI (dari *To cite this article*), singkatan (dari URL jurnal di header), judul bagian (mis. *CONCLUSIONS*), format tanggal riwayat artikel, dan apakah volume ikut dicetak miring. Periksa/ubah, lalu klik **Simpan jurnal**.
4. Jurnal baru muncul di pilihan **Template** Templating, dan profilnya juga tersedia di Tempel & Rapikan. Header, footer, logo, dan gaya diambil dari contoh; isi artikel dan data penulis contoh tidak ikut disimpan (catatan kaki, komentar, properti file, ekstensi seperti Paperpal, dan font tersemat dibuang).

Jurnal tambahan tersimpan di add-in pada komputer/akun tersebut (IndexedDB). Daftar **Jurnal tambahan** menyediakan **unduh kerangka** (cadangan / dibagikan) dan **hapus**.

**Bookmark & tautan sitasi** (JEPSI dan IJOBER, seperti naskah copyedit): setiap entri daftar pustaka diberi bookmark (*NamaTahun*, mis. *Kotb2020*), judul tabel/gambar *figtbl_tbl_1* / *figtbl_fig_1*; sitasi di teks — *(Kotb et al., 2020)*, *Turetken et al. (2020)*, *Kellett, Humphrey, & Sleeth (2006)*, *(IIA, 2020)* — serta sebutan *Table 1* / *Figure 1* ditautkan (biru) ke bookmark tersebut. Ringkasan hasil menyebutkan referensi yang tidak dikutip di teks dan sitasi yang tidak punya pasangan di daftar pustaka.

Pola halaman depan yang dikenali: penulis dengan superskrip angka (Nama¹ … ¹Instansi), penulis dan instansi bergantian per baris, tabel penulis (nama di sel atas, instansi di sel bawahnya), afiliasi yang memuat e-mail/ORCID, tabel ARTICLE INFO / ABSTRACT, abstrak terstruktur (*Purpose – …*, label dibuat bold), keywords satu baris atau satu per baris, dan tanggal dalam berbagai format (mis. *Jun, 01 2026*, *25-06-2026*, *30.06.2026* → *June 1, 2026*).

Aturan pemetaan: judul tingkat atas dikenali dari cara naskah menulis judul bagiannya (Heading 1, atau teks KAPITAL bold). Judul tingkat atas lain setelah METHOD masuk ke RESULTS AND DISCUSSION sebagai sub-heading; *Results* dan *Discussion* terpisah digabung ke RESULTS AND DISCUSSION; Appendix dilewati.

**Mode "Posisi kursor"**: isi disisipkan di posisi kursor, bukan di akhir bagian.

**Gambar** di tempelan diabaikan. Sisipkan gambar langsung di Word, lalu tempel caption-nya lewat add-in.

**Tips akurasi deteksi**: menyalin dari Word, Google Docs, atau ChatGPT paling akurat karena format bold/italic ikut terbawa. Untuk teks polos (Notepad/PDF), sub-heading dikenali dari ciri "pendek, diawali huruf kapital, tanpa titik di akhir".

## 4. Template untuk jurnal lain

Tab **Template** → **Duplikat**, beri nama (misalnya "Jurnal X"), lalu ubah ukuran, spasi, hanging, kutipan, dan **Daftar bagian artikel** (judul bagian beserta nama lainnya, misalnya *Pendahuluan*, *Metode Penelitian*). Profil tersimpan di komputer itu. Gunakan **Ekspor** untuk menyalin profil ke komputer lain.

## 5. Struktur file

```
manifest.xml          definisi add-in (ganti YOUR-SITE)
src/taskpane.html     panel
src/taskpane.js       antarmuka
src/docgen.js         Templating: naskah .docx -> dokumen baru berformat template (tanpa Office.js)
src/skeleton.js       Templating: membuat kerangka template jurnal baru dari satu naskah copyedit (tata letak JEPSI/IJOBER)
src/meta.js           Templating: baca halaman depan naskah (judul, penulis vs instansi, e-mail, abstrak, keywords, tanggal)
src/templates/        kerangka template per jurnal (jepsi.docx, ijober.docx: halaman depan berisi penanda {{TITLE}}, {{AUTHORS}}, … yang diisi add-in)
src/vendor/jszip.min.js  pustaka ZIP (JSZip 3.10.1, MIT)
src/engine.js         deteksi heading/referensi & aturan format (tanpa Office.js)
src/math.js           rumus: LaTeX/teks/MathML/OMML Word -> persamaan Word (OMML), MathML, LaTeX
src/word-ops.js       operasi ke dokumen Word (Office.js, WordApi 1.3+)
assets/               ikon
tests/                uji otomatis (Playwright)
```

Kebutuhan: Word 2016 ke atas / Microsoft 365 / Word Mac / Word web. Fitur "Hapus sisipan terakhir" butuh WordApi 1.4 (Microsoft 365 / Word 2021).

## 6. Catatan versi

**v13.3:** **Tambah jurnal dari file contoh** di Templating: jurnal yang tata letaknya sama dengan JEPSI/IJOBER cukup ditambahkan dengan mengunggah satu naskah copyedit-nya (header, logo, nama jurnal, DOI, judul bagian, format tanggal diambil otomatis); profilnya juga bisa dipakai di Tempel & Rapikan.

**v13.2:** Templating **IJOBER** (mengacu *Copyediting IJOBER FIX1*): halaman depan gaya IJOBER, judul bagian & sub-heading bernomor, rumus teks, kutipan wawancara. **Tambah jurnal dari file contoh** (untuk jurnal yang tata letaknya sama dengan JEPSI atau IJOBER, tetapi header/footer, logo, nama jurnal, DOI, atau judul bagiannya berbeda — mis. *Social Transformation, Data and Society* yang sekeluarga dengan JEPSI):
1. Di tab **Templating**, buka **+ Tambah jurnal dari file contoh**.
2. Pilih **satu naskah copyedit (final)** jurnal tersebut (.docx), atau pakai dokumen yang sedang terbuka. Tata letak dasar (seperti JEPSI / seperti IJOBER) ditebak otomatis dan bisa diubah.
3. Add-in membaca nama jurnal & awalan DOI (dari *To cite this article*), singkatan (dari URL jurnal di header), judul bagian (mis. *CONCLUSIONS*), format tanggal riwayat artikel, dan apakah volume ikut dicetak miring. Periksa/ubah, lalu klik **Simpan jurnal**.
4. Jurnal baru muncul di pilihan **Template** Templating, dan profilnya juga tersedia di Tempel & Rapikan. Header, footer, logo, dan gaya diambil dari contoh; isi artikel dan data penulis contoh tidak ikut disimpan (catatan kaki, komentar, properti file, ekstensi seperti Paperpal, dan font tersemat dibuang).

Jurnal tambahan tersimpan di add-in pada komputer/akun tersebut (IndexedDB). Daftar **Jurnal tambahan** menyediakan **unduh kerangka** (cadangan / dibagikan) dan **hapus**.

**Bookmark & tautan sitasi** otomatis untuk JEPSI dan IJOBER (sitasi → entri daftar pustaka, *Table/Figure N* → judul tabel/gambar). Pembacaan penulis dengan angka superskrip Unicode (*Raspati¹\**). Kolom tabel pendek tidak lagi terpotong.

**v13.1:** Templating membaca **dokumen yang sedang terbuka** (tidak perlu upload) dan **memeriksa kelengkapan** naskah lebih dulu: judul, penulis, afiliasi, e-mail, abstrak, keywords, dan semua bagian template. Data halaman depan diambil dari naskah (penulis dan instansi dipisah otomatis, termasuk dengan nama negara); yang tidak ada bisa diisi manual, dan baru memakai data contoh bila tetap kosong. *To cite this article* disusun otomatis.

**v13.0:** fitur baru **Templating** (menu paling atas): unggah naskah .docx → dokumen Word baru berformat template **JEPSI** (isi IMRAD, sub-heading, tabel, gambar, rumus, referensi; halaman depan berisi data contoh). Lebar kolom tabel mengikuti isi seperti AutoFit Word.

**v12.7:** warna tabel dihapus per baris dan per sel (warna yang dipasang langsung di sel juga hilang), untuk semua jurnal.

**v12.6 — perbaikan umum untuk semua jurnal:**

Perbaikan Rapikan yang bukan soal tampilan khas VOICE kini berlaku untuk **semua template** (AIEDS, JEPSI, VOICE, IJOBER, COMIT). Ukuran, spasi, dan perataan tetap mengikuti template masing-masing.
- Baris kosong di dalam bagian dibuang. Tepat satu baris kosong disisakan sebelum judul bagian. Paragraf gambar, rumus, dan section break tetap, dan gambar dibuat di tengah.
- Paragraf bergaya Normal (Web) / No Spacing / Heading dijadikan Normal (spasi otomatis ±14 pt hilang), kecuali bila template memang memakai gaya lain (mis. judul bagian IJOBER bergaya Heading 1).
- Judul KAPITAL lain di dalam Introduction–Discussion menjadi sub-heading (huruf kalimat, akronim tetap).
- Judul KAPITAL penutup yang tidak ada di template (FUNDING, DATA AVAILABILITY STATEMENT, …) diseragamkan dengan judul bagian template.
- Tabel:
  - warna latar sel dihapus;
  - margin sel kiri/kanan standar Word;
  - judul kolom bold dan perataan sel diterapkan per sel.
- Abstrak ikut dirapikan oleh *Rapikan seluruh dokumen* (font, ukuran, perataan, label terstruktur bold).

Tetap **khusus VOICE**:
- garis ungu di atas judul dan judul artikel 14 pt 6/6;
- header & footer halaman 1 dan 2 dst.;
- latar ungu abstrak dan judul ABSTRACT biru;
- perataan sel otomatis (angka di tengah, teks rata kiri-kanan) dan sel 6/6 pt;
- catatan **p < .01 bold;
- REFERENCES tanpa baris kosong di atasnya.

**v12.5 (VOICE):**
- Tabel: warna latar sel (mis. judul kolom ungu muda) dihapus, seperti template yang tanpa warna; garis abu-abu antarbaris diganti garis gaya APA.
- Footer halaman 1 diseragamkan dengan template:
  - "Corresponding Author" diubah menjadi "Correspondence Author";
  - hanya satu baris kosong di atasnya;
  - nama jurnal di *To cite this article* italic;
  - *Page N of M* Cambria 11 bold.

**v12.4 (uji naskah Willie, revisi 2):**
- Judul KAPITAL tambahan setelah bagian penutup yang tidak ada di template VOICE (mis. FUNDING, DECLARATION OF COMPETING INTEREST, DATA AVAILABILITY STATEMENT) kini diseragamkan: judul 12 pt bold tengah 0/6 pt dengan satu baris kosong di atasnya, isi 11 pt 6/6 pt.
- Garis ungu footer halaman 1 juga dikenali untuk "Corresponding Author" (bukan hanya "Correspondence Author").

**v12.3 (header & footer VOICE):**
- **Header halaman 2 dst.** (ganjil dan genap) ditulis ulang seperti template:
  - nama jurnal Cambria 11 bold di tengah;
  - garis tipis;
  - running head *Penulis et al. │ Judul singkat….* Cambria 10 bold (│ di tengah, judul rata kanan);
  - dua baris kosong, sehingga teks halaman mulai di posisi yang sama dengan template.
  - Teks running head yang sudah ada di dokumen dipakai apa adanya.
- **Footer halaman 2 dst.** (*212 | Journal …* dan *Journal … | 213*): Cambria 10 bold.
- **Footer halaman 1**:
  - garis ungu (#7030A0, 1,5 pt) di atas *Correspondence Author* ditambahkan bila belum ada;
  - spasi sebelum *Correspondence Author* 3 pt;
  - *Page N of M* bold.
- Header halaman 1 (logo, nama jurnal, DOI) tidak diubah.

**v12.2:**
- Judul artikel VOICE dirapikan seperti template: gaya Normal (tidak lagi ikut muncul sebagai heading di Navigation), di tengah, Cambria 14 bold, spasi 6 pt sebelum dan sesudah. Spasi 6 pt di atas judul itulah yang memberi jarak antara garis ungu dan teks judul; tanpa itu garisnya menempel ke judul.
- Perbaikan pesan Word *"A table in this document has become corrupted"*: pembersihan jarak antarsel tabel lewat OOXML (v12.1) dihapus karena mengganti tabel secara utuh. Margin sel tetap dirapikan lewat pengaturan biasa.
- Baris kosong di antara dua tabel tidak pernah dihapus semua (satu disisakan), supaya kedua tabel tidak menyatu.

**v12.1 (perbaikan Rapikan VOICE, hasil uji di Word):**
- Template VOICE yang sudah tersimpan dari versi lama kini **otomatis diperbarui** ke format terbaru. Sebelumnya nilai lama (judul bagian 6/6 pt, referensi hanging 0,83 cm, sel tabel rata kiri) tetap dipakai sehingga Rapikan tampak tidak mengubah apa-apa. Batas kata yang Anda atur tetap.
- **Baris kosong** di dalam bagian dibuang (paragraf gambar, rumus, objek, dan section break tetap). Sebelum tiap judul bagian disisakan tepat satu baris kosong, kecuali REFERENCES (tanpa baris kosong, spasi 12 pt).
- Paragraf bergaya **Normal (Web) / No Spacing / Heading 2–3** dijadikan Normal seperti template. Normal (Web) membawa spasi otomatis ±14 pt yang tidak hilang hanya dengan mengubah spasi sebelum/sesudah.
- Tabel:
  - Judul kolom sekarang benar-benar **bold dan di tengah**.
  - Perataan isi diterapkan per sel (sebelumnya yang berubah posisi baris, bukan teksnya).
  - Margin sel kiri/kanan kembali 0,19 cm.
- Paragraf gambar dibuat di tengah dengan spasi 6/6 pt.
- Latar ungu abstrak juga diberikan ke sel abstrak, untuk Word yang belum mendukung latar paragraf lewat add-in.

**v12:**
- Menu **Tempel keseluruhan** dan **Tempel bagian** digabung menjadi satu menu **Tempel & Rapikan**: 1. Tempel seluruh artikel, 2. Rapikan seluruh dokumen, 3. Tempel & rapikan per bagian.
- **VOICE** diselaraskan dengan naskah copyedit terbaru (perubahan ini hanya berlaku untuk VOICE; template jurnal lain tidak berubah):
  - Judul bagian (INTRODUCTION, METHOD, RESULTS AND DISCUSSION): 12 pt bold, tengah, spasi 0 pt sebelum / 6 pt sesudah; REFERENCES 12 pt sebelum. Baris kosong sebelum judul bagian dilengkapi saat Rapikan.
  - Judul KAPITAL lain di dalam Introduction–Discussion (mis. LITERATURE REVIEW) dijadikan sub-heading: huruf kalimat, 11 pt bold, rata kiri-kanan, 6/6 pt. Akronim (AI, ICT, TVET, GenAI, …) dipertahankan.
  - Caption tabel & gambar 10 pt (label bold), catatan signifikansi di bawah tabel (`**p < .01`) 10 pt bold.
  - Tabel: isi sel 10 pt, spasi 6/6 pt; judul kolom bold di tengah; kolom angka/kode (3.31, <.001, H1, Supported) di tengah, kolom teks rata kiri-kanan; garis gaya APA.
  - Referensi: hanging 1,27 cm, spasi 3/3 pt, nama jurnal + volume italic otomatis.
  - Abstrak: teks hitam 10 pt rata kiri-kanan, label *Purpose – * (label dan pemisah) bold, latar paragraf ungu muda #CBC3E3, judul ABSTRACT 12 pt bold biru #2F5496. Abstrak kini ikut dirapikan (juga tombol **Rapikan isi yang ada** di kartu ABSTRACT). Latar paragraf butuh Word desktop versi baru (Microsoft 365).
  - **Garis ungu** (#7030A0, 2,25 pt) di atas judul artikel ditambahkan otomatis saat **Rapikan seluruh dokumen** bila hilang (misalnya terhapus waktu judul ditempel ulang).

**v11.2:**
- Perbaikan error *GeneralException (Document._GetObjectByReferenceId)* saat "Hapus isi semua bagian…" / "Hapus isi bagian ini" pada bagian paling akhir dokumen (biasanya REFERENCES).

**v11.1 (tabel):**
- Tabel yang ditempel atau dirapikan otomatis **AutoFit to contents** dan diletakkan di tengah. Butuh Word desktop versi baru (Microsoft 365); di versi lama lebar tabel dibiarkan dan add-in memberi tahu.
- Baris judul kolom diberi **Repeat as header row** (diulang di atas tiap halaman). Judul kolom dua baris (sel gabungan) dikenali, sehingga kedua barisnya diulang dan garis APA ada di bawah baris kedua.
- Bisa diatur di Template → Tabel yang ditempel: Lebar tabel (contents / window / biarkan), ulangi baris judul, posisi tabel.

**v11:**
- Rapikan di References menghapus referensi ganda (IEEE: nomor & sitasi di teks disesuaikan).
- Tombol **Rapikan semua** di menu Tempel keseluruhan.

**v10.1 (perbaikan error "GeneralException (Paragraph.insertOoxml)"):**
- Rumus yang disalin dari persamaan Word sebagai teks (huruf matematika 𝑖 𝑡 𝜀) kini dibaca utuh; sebelumnya hurufnya terpotong sehingga Word menolak rumusnya. `SHIP𝑖𝑡`, `Yit` → SHIPᵢₜ, Yᵢₜ; `1.58×10−7` → 1.58 × 10⁻⁷.
- Teks biasa di dalam rumus (`\text{…}`) ditulis sesuai aturan format rumus Word. Semua rumus yang dibuat add-in kini diperiksa terhadap aturan itu di uji otomatis.
- Bila Word tetap menolak satu rumus, rumus itu disisipkan sebagai teks berformat (subskrip/superskrip) dan **sisipan lain tetap berjalan**; jumlahnya dilaporkan.
- Baris definisi/daftar seperti "Yit = District-level economic growth …" atau "Volume Loading (VOLLOADING = …; p = …)" tidak lagi dianggap rumus atau sub-heading.
- Tempel teks polos dari Word: tabel (sel dipisah Tab) disusun kembali jadi tabel, termasuk sel yang terpotong ganti baris; "a. Maritime …" tidak lagi tergabung dengan judul di atasnya.
- Tempel keseluruhan: judul bagian yang diketik huruf biasa tetapi tampil KAPITAL karena format Word (gaya Heading / All Caps) juga dikenali.

**v10:**
- Menu baru **Tempel keseluruhan** (paling atas): satu kali tempel untuk seluruh artikel, dipecah otomatis per Heading 1 sesuai daftar bagian template jurnal. Menu tempel lama berganti nama menjadi **Tempel bagian**.
- Teks polos yang tiap paragrafnya satu baris panjang tidak lagi tersambung menjadi satu paragraf.

**v9.1 (rumus):**
- Rumus dari ChatGPT yang **backslash-nya hilang** saat disalin (rumus diapit `[` … `]` di baris sendiri, `(x_i)` di dalam kalimat, `\sigma!\left(`, `{0,1}`) kini dikenali, baik ditempel sebagai teks polos maupun dari Word (satu baris per paragraf). Rumus baris menjadi persamaan Word bernomor (dari `\tag{1}`), rumus dalam kalimat menjadi huruf miring dengan subskrip/superskrip asli.
- **Rapikan** juga memperbaiki rumus seperti itu yang sudah terlanjur ada di dokumen.
- Huruf khusus ℝ, 𝒟, ℒ (`\mathbb`, `\mathcal`), simbol ⊙ ⊕ ⊗ dan lainnya, `aligned` dengan baris rata di tanda "=", serta `\log`/`\sum` di dalam rumus panjang ditampilkan dengan benar.
- Kalimat pengantar rumus ("The gating vector is computed as") tidak lagi dianggap sub-heading; "Algorithm 3." dikenali sebagai caption.
- Tabel yang tersalin sebagai baris-baris teks (satu sel per baris, setelah "Table 4. …") disusun kembali menjadi tabel; jumlah kolom ditebak otomatis.
- Rumus tanpa pembuka "[" tidak lagi menelan kalimat sebelumnya; `1000,t` (aslinya `1000\,t`) diperbaiki.
- Heading gaya IEEE (IV. → A. → 1)) mendapat tingkat yang benar.

**v9:**
- Template jurnal baru.
- Daftar pustaka gaya **IEEE** bernomor ([1] …): nomor dipertahankan, nama jurnal / judul buku dimiringkan otomatis bila tempelan tanpa italic, "doi: 10.…" tidak diubah, dan referensi yang terputus (salinan PDF) disambung dengan benar. Atur di Template → Referensi → *Gaya referensi*.
- Ukuran judul bisa diatur per bagian (mis. judul bagian penutup 11 pt sementara judul utama 12 pt) — Template → Daftar bagian artikel.
- Catatan tabel: pilihan label "Note." tebal dan seluruh catatan miring.
- Deteksi sub-heading dari teks polos: heading yang langsung diikuti sub-heading (mis. "Theoretical Background" lalu "Social media usage motivation") kini dikenali keduanya.
- Cek: perbandingan halaman awal cite dengan penomoran dokumen diperbaiki.

**v8.1:**
- **Rapikan** sekarang mengubah rumus yang masih berupa teks menjadi persamaan Word (lihat bagian *Rumus*).

**v8:**
- Tab baru **Rumus**: buat rumus dari LaTeX atau teks biasa, salin dari Word/ChatGPT/Wikipedia, sisipkan sebagai persamaan Word asli bernomor, ubah teks terpilih jadi rumus, ambil rumus dari dokumen, dan salin sebagai LaTeX/MathML/teks. Dilengkapi pustaka 20 rumus penelitian.
- Tempel isi bagian: rumus dari Word, ChatGPT, dan web tidak lagi hilang atau menjadi gambar, tetapi masuk sebagai persamaan Word. Baris rumus berupa teks ikut diubah (bisa dimatikan di Template → Rumus / persamaan).
- Pengaturan rumus per jurnal: penomoran, posisi, ukuran, dan spasi.
- Setelah memperbarui file di GitHub, panel otomatis memuat versi baru (tidak perlu hapus cache).

**v7:**
- Kutipan wawancara mengikuti **APA 7** untuk semua jurnal (lihat di atas).
- Baris persamaan (Y = β0 + …) dikenali dan tidak dianggap sub-heading.
- Sub-heading "Theme 1: …" yang panjang dikenali.
- Cek: article history dalam satu baris "(Received: …; Revised: …; Accepted: …)", rentang halaman di header ("Page 57-71") dibandingkan dengan penomoran dokumen, dan *cite* tidak wajib untuk jurnal yang tidak memakainya.

**v6.1:**
- Perbaikan error *GeneralException (TableCell.cellIndex)* saat mengganti/mengosongkan abstrak di tabel yang punya sel gabungan. Add-in tidak lagi memakai nomor baris/kolom sel; sel abstrak dikenali dari isinya.
- Rapikan tabel juga tidak lagi memakai nomor sel, jadi aman untuk tabel bersel gabungan.

**v6 (perbaikan bug):**
- Abstrak yang disalin dari dalam tabel sekarang terbaca. Kalau seluruh tabel halaman depan ikut tersalin, *Article info*, *Keywords* beserta butirnya, *Article history*, *cite*, dan lisensi otomatis dilewati.
- Mengganti abstrak yang terdiri dari beberapa paragraf memakai ulang paragraf yang ada, sehingga tidak error di sel tabel dan latar warnanya terjaga.
- Hitung kata abstrak tidak lagi ikut menghitung teks *To cite this article*.
- Panel tetap aktif walaupun Word lambat siap saat pertama dibuka.
- Kompatibel dengan Word for Mac versi lama (tanpa regex *lookbehind*).
- Rapikan: label caption ("Table 1.") dibold, baris persamaan "(1)" tidak diubah.
- Menyisipkan setelah daftar bernomor/berpoin tidak membuat isi baru ikut bernomor.
- Catatan kaki/komentar dari clipboard Word tidak ikut tertempel.
- "Figure 1" yang berdiri sendiri dikenali sebagai caption, bukan sub-heading.
