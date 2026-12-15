# Cek Sitasi — Add-in Microsoft Word

Panel samping di Word yang memakai mesin **cek-sitasi** yang sama dengan versi web. Fitur dipilih dari rel ikon teal yang mengambang di sisi kanan panel (Validator, Template, Istilah, Metadata, Tautkan, Konversi, Laporan, dan Setelan di bawah garis tipis); nama fitur muncul saat kursor diarahkan ke ikonnya. Pemeriksaan berjalan otomatis; ikon kecil **Periksa ulang** di samping pilihan gaya memaksa periksa ulang. Saat dokumen diedit, semua hasil diperbarui otomatis: Validator & Metadata langsung, Template & Istilah ±3 detik setelah ketikan terakhir bila tabnya terbuka (atau saat tabnya dibuka), dan pratinjau Tautkan/Konversi/Laporan dibuat ulang. Bisa dimatikan di Setelan.

| Tab | Yang dilakukan |
|---|---|
| **Validator** | Membaca dokumen yang sedang terbuka, langsung mendeteksi masalah sitasi & daftar pustaka **APA 7** / **IEEE** / **Harvard** (umum & Emerald), lalu menampilkan kartu saran ala Paperpal: teks lama dicoret → teks baru, tombol **Terima / Lihat**, ikon **×** untuk mengabaikan, dan **Terima semua**. Diperiksa ulang otomatis saat dokumen diedit. |
| **Template** | Cek template jurnal: jumlah kata Judul, Abstrak, Introduction, Method, Results and Discussion, Conclusion & total (dihitung dengan aturan Word), **How to cite** (rentang halaman vs halaman sebenarnya, kesesuaian judul, penulis/tahun/volume/DOI vs header, DOI terpotong, isian templat), **halaman judul** (nomor afiliasi penulis, nama jurnal lain di header/footer), kata kunci alfabetis, **article history** (Received/Revised/Accepted: terbaca & valid, urutan, jarak Received → Accepted minimal 3 bulan, Received → Revised 2 bulan, Revised → Accepted 2–3 minggu, Accepted → Published 10–14 hari — bisa diatur, tidak melewati bulan terbit, format seragam), **header & footer** (isian templat Author/Title…/XXXX/Month/DOI xxx, running head penulis, running title, rentang halaman), serta tanda baca How to cite dan inisial lengkap penulis — pemeriksaan tab *Cek* dari add-in word-template. Lihat di bawah. |
| **Istilah** | Cek **konsistensi istilah & nama variabel**: istilah yang sama ditulis dengan beberapa cara (tunggal/jamak, tanda hubung, huruf kapital di tengah kalimat), salah ketik di dalam istilah, ejaan UK/US bercampur, singkatan (kepanjangan ganda, dua nama untuk instrumen yang sama, dipakai sebelum didefinisikan, tidak dipakai), kemungkinan sinonim dalam nama variabel, dan kata kunci yang tidak muncul di naskah. Bisa diseragamkan sekali klik atau dijadikan komentar Word. Lihat di bawah. |
| **Metadata** | Setara tab DOI/Scopus/Rentang Tahun di versi web: status DOI per referensi (valid / sedikit berbeda / milik karya lain / tidak ada di CrossRef / tanpa DOI) dengan tabel Naskah vs CrossRef, **Cari DOI** + **Pakai DOI ini**, status **Scopus** dari Scopus Source List, persentase referensi **3/5/10 tahun terakhir**, dan **Laporan metadata** sebagai komentar Word. |
| **Tautkan** | Tautkan sitasi ke entri daftar pustaka — dua cara (lihat di bawah): *Salinan tertaut* memakai `link-engine.js` versi web apa adanya, atau *Langsung di dokumen*. |
| **Konversi** | Konversi gaya antar APA 7, IEEE, Harvard (umum), dan Harvard (Emerald) ke segala arah, dengan pratinjau dan laporan per entri (siap / perlu dicek / tidak dikonversi + tombol Lihat). |
| **Laporan** | **Laporan keseluruhan**: hasil Validator, Metadata (DOI, Scopus, tahun), dan Cek Template sekaligus menjadi **komentar Word** + sorotan warna dalam **satu dokumen**, dengan ringkasan di judul naskah — setara "Naskah Asli dengan Highlight + Komentar Word" di versi web. Lihat di bawah. |

## Harvard

Harvard tidak punya satu pedoman resmi, jadi add-in mendukung dua bentuk yang paling banyak dipakai dan memilihnya otomatis dari daftar pustaka (bisa juga dipilih manual di menu **Gaya**):

| | Harvard (umum — Cite Them Right) | Harvard (Emerald) |
|---|---|---|
| Sitasi | (Smith and Jones, 2020), Brown *et al.* (2019) | sama |
| Jurnal | Smith, J. and Jones, K. (2020) 'Judul', *Jurnal*, 21(4), pp. 1–20. Available at: https://doi.org/… | Smith, J. and Jones, K. (2020), "Judul", *Jurnal*, Vol. 21 No. 4, pp. 1-20, doi: 10.…. |
| Buku | Adams, P. (2018) *Judul*. New York: Springer. | Adams, P. (2018), *Judul*, Springer, New York. |
| Dipakai oleh | banyak kampus & jurnal | jurnal Emerald Publishing (mis. JPBAFM) |

Varian Emerald dikenali dari "(Tahun)," setelah nama penulis. Pemeriksaan Harvard mencakup: "and" (bukan "&") di sitasi — termasuk di dalam kelompok sitasi —, *et al.* untuk 3+ penulis, urutan dalam kurung, urutan alfabetis daftar pustaka (**Urutkan daftar referensi**), penghubung penulis tanpa koma Oxford, inisial rapat (M.Z.), format DOI, cetak miring nama jurnal/judul buku, referensi yang tidak disitasi, dan akhiran tahun a/b hanya bila daftar penulisnya identik. Kutip lurus ('…') pada Harvard umum dianggap sah. Catatan "varian institusi" ditampilkan sekali di atas daftar saran, bukan di setiap entri.


## Tautan: dua cara

| | Salinan tertaut (lengkap) | Langsung di dokumen ini |
|---|---|---|
| Mesin | `link-engine.js` versi web, tanpa perubahan | Office.js |
| Hasil | Dokumen baru dibuka di jendela Word lain; naskah asli tidak diubah | Naskah yang sedang terbuka |
| Word yang didukung | Word 2016/2019/2021/365 di Windows & Mac (WordApi 1.3 + File API) | WordApi 1.4 (Word 2021/365, Word di web); Word lama dicoba lewat mode kompatibilitas |
| Fitur | Sitasi ↔ referensi, URL/DOI referensi, perbaikan tautan eksternal + pembersihan parameter pelacakan, Figure/Table, highlight, field Zotero/Mendeley dipertahankan, idempoten, cek integritas OOXML | Sitasi ↔ referensi, DOI/URL referensi |

**Warna tautan sitasi** berlaku untuk kedua cara: default **Biru Word (#0563C1)**, atau Biru klasik (#0000FF), **Warna lain…** (pemilih warna bebas), atau *Biarkan seperti aslinya*. Pilihan disimpan per perangkat. Hanya warna yang diubah; garis bawah asli dipertahankan.

Bila Word tidak bisa membuat bookmark, cara "langsung" otomatis beralih ke "salinan tertaut". Word di web tidak mengizinkan add-in membaca file .docx, jadi di sana hanya cara "langsung" yang tersedia (dan memang didukung penuh).

## Cek template

Tombol **Periksa template** membaca file dokumen utuh (badan, tabel, kotak teks, catatan kaki, header/footer, pengaturan nomor halaman). Batas tiap bagian diatur di **Setelan › Aturan template jurnal** (tersimpan per perangkat; bawaan: judul ≤ 20 kata, abstrak 150–250 kata, 3–6 kata kunci; Introduction, Method, Results and Discussion, Conclusion, dan total hanya ditampilkan jumlahnya sampai batasnya diisi).

**Jumlah kata — aturan Word.** Kata dipisah spasi apa pun, en dash (–) dan em dash (—): "2023–2024" = 2 kata, dash yang berdiri sendiri (" – ") tidak dihitung, tanda hubung dan garis miring tidak memisah ("self-efficacy", "Originality/Value" = 1 kata), token tanda baca yang berdiri sendiri ("&", "…") = 1 kata. Kode field, teks terhapus (Track Changes), teks tersembunyi, dan nomor daftar otomatis tidak dihitung. Jumlah per bagian = semua teks dari bawah heading sampai heading utama berikutnya (termasuk isi tabel & caption, bisa dimatikan), tanpa heading itu sendiri. Total = badan naskah + kotak teks + catatan kaki + catatan akhir, seperti bilah status Word; header & footer tidak dihitung. Office.js tidak menyediakan angka hitungan kata Word, jadi aturannya ditiru — bila ada selisih dengan Word, laporkan contohnya.

**Bagian.** Heading utama dikenali dari contoh "Introduction"/"Pendahuluan": paragraf pendek di luar tabel dengan format yang sama (ALL CAPS, bernomor tingkat 1, atau gaya Heading 1). Subjudul (mis. "Research Design", "3.1 …") tidak memotong bagian. Bila tidak ada "Results and Discussion", Results + Discussion dijumlahkan. Abstrak dibaca dari sel tabel halaman pertama maupun paragraf biasa; label struktur (Purpose –, Methods – …) ikut dihitung, kalimat lisensi CC BY tidak.

**How to cite** dicari di badan naskah, tabel, kotak teks, dan header/footer halaman pertama.
- *Rentang halaman*: halaman sebenarnya = nomor awal dari Insert › Page Number › Format Page Numbers › Start at, ditambah jumlah halaman − 1. Jumlah halaman dari tata letak Word (WordApiDesktop 1.2, Microsoft 365 desktop); di versi lain dari statistik halaman yang dicatat Word di file. Juga memeriksa en dash dan angka "Page 1 of N" di footer. Tombol **Ubah jadi …** memperbaiki langsung (juga di footer).
- *Judul*: judul naskah (paragraf berhuruf terbesar sebelum abstrak) dipakai sebagai acuan untuk memisahkan judul dari nama jurnal di How to cite, lalu dibandingkan: sama persis, hanya beda kapitalisasi (APA 7: sentence case), atau beda kata (ditampilkan per kata). **Samakan dengan judul naskah** mengganti judul di How to cite.
- *Data lain*: penulis & inisial vs byline, volume/nomor & tahun vs header, DOI vs header dan pola vXiY di DOI, DOI yang terpotong (mis. `…/jepsi.v2i2.` tanpa nomor artikel), nama jurnal vs header, awalan "Doi." yang tidak perlu. How to cite yang masih isian templat (`X(X)`, `XX-XX`, `xxxx`) dilaporkan tersendiri.
- *Halaman judul*: nomor afiliasi penulis ("Nama1, Nama2, Nama3") dicocokkan dengan baris afiliasi ("1…", "2…") — nomor yang hilang, tidak dipakai, atau dipakai dua baris dengan isi berbeda; dan nama jurnal lain di header/footer (sisa templat jurnal lain). Angka "Page X of N" di footer hanya dibandingkan bila diketik manual, bukan field NUMPAGES.

**Kata kunci**: urutan alfabetis (tanpa membedakan huruf besar/kecil) dan jumlahnya; **Urutkan kata kunci** menukar isinya tanpa mengubah tanda baca.

**Laporan komentar.** Tombol **Jadikan komentar Word** di tab Template menempelkan hasilnya sebagai komentar Word berawalan `[Cek Sitasi · Template]`: jumlah kata di heading tiap bagian (pilihan: sertakan juga yang sudah sesuai, tanpa sorotan), rentang halaman dan judul tepat di teks How to cite, data lain di label "To cite this article", kata kunci di label "Keywords". Merah = perlu diperbaiki, kuning = perlu dicek. How to cite yang ada di footer dikomentari di judul naskah, karena Word tidak mengizinkan komentar di footer. Hasil yang di-**Abaikan** (tombol × di tabel jumlah kata atau di pojok kartu) tidak ikut komentar maupun angka di tab; tetap tampil redup dan bisa dikembalikan, diingat per naskah. Membuat ulang hanya mengganti komentar template; komentar validator (tab Laporan) dan komentar reviewer tidak tersentuh, dan sebaliknya. Di Word 2016/2019, atau bila tab Laporan diatur ke *Salinan berkomentar*, komentar ditulis ke salinan.

## Konsistensi istilah

Tab **Istilah** memeriksa judul, abstrak, kata kunci, dan isi naskah (daftar pustaka dan halaman depan — penulis, afiliasi, info artikel — diabaikan). Pemeriksaannya berbasis aturan dan berjalan di perangkat, tanpa layanan AI:

1. Setiap frasa 1–5 kata diberi **kunci konsep**: huruf kecil, ejaan US, tiap kata dijadikan tunggal, pemisah dihapus — jadi *Social Skills Training*, *social skill training*, *pre-test* dan *pretest* dikenali sebagai istilah yang sama dengan bentuk dasarnya. Potongan yang hampir selalu muncul di dalam frasa yang lebih panjang (*skill training* di dalam *social skill training*) dilebur ke frasa utuhnya, dan frasa yang diawali/diakhiri kata kerja (*findings suggest*, *scores decreased*) bukan nama istilah.
2. Yang dilaporkan dalam satu istilah: **tunggal/jamak pada kata penjelas** (*social skill training* vs *social skills training*; jamak kata inti — kata terakhir atau kata sebelum *of* — mengikuti kalimat dan tidak dipermasalahkan, begitu pula pola subjek–predikat), **digabung/tanda hubung/spasi** (*pretest* vs *pre-test*; spasi vs tanda hubung hanya untuk awalan terikat seperti *pre-, post-, self-, non-, co-, multi-*, karena kata sifat majemuk seperti *decision-making process* memang ditulis dengan tanda hubung), dan **huruf kapital di tengah kalimat** (*Social Skill Training* vs *social skill training*, *academic Stress*). Awal kalimat, heading, judul, isi tabel, definisi singkatan, dan bagian dari nama berhuruf kapital yang lebih panjang (*Academic Stress Rating Scale*) tidak dihitung.
3. **Salah ketik dalam istilah**: *behavioural intension* (1×) di samping *behavioural intention* (10×), bila kata yang berbeda itu tidak dipakai di bagian lain naskah.
4. **Ejaan UK/US** untuk kata yang sama (*behavioural/behavioral*, *programme/program*, *organise/organize*, *counselling/counseling*, *centre/center*) — hanya bila kedua ejaan sama-sama dipakai; saran mengikuti ragam yang dominan.
5. **Singkatan**: kepanjangan dikenali dari pola *Nama Lengkap (NL)*, *NL (Nama Lengkap)*, dan *(hereafter NL)*, dicocokkan dengan huruf awal kata. Dilaporkan bila satu singkatan punya beberapa kepanjangan, satu nama punya beberapa singkatan, dua singkatan untuk nama yang hanya berbeda satu kata dan tidak pernah disebut bersama (mis. *Mobile Learning Readiness Scale (MLRS)* vs *… Inventory (MLRI)*), dipakai sebelum didefinisikan, didefinisikan ulang, tidak pernah dipakai, bentuk panjang masih ditulis setelah disingkat, atau dipakai ≥3× tanpa definisi.
6. **Kemungkinan sinonim dalam nama variabel** dari kamus sinonim akademik EN & ID (mis. *academic stress / educational stress / academic pressure*, *job satisfaction / work satisfaction*, *learning achievement / learning performance*, *kualitas pelayanan / kualitas layanan*, *kepuasan pelanggan / kepuasan konsumen*). Dua istilah yang pernah disebut bersama dalam satu kalimat dianggap memang konsep berbeda dan tidak dilaporkan.
7. **Kata kunci** yang tidak muncul di abstrak/isi (semua katanya tidak pernah muncul dalam satu kalimat), dengan usulan bila tampaknya salah ketik (*Behavioural Dimantion* → *Behavioural Dimension*).

Bentuk yang paling sering dipakai menjadi saran. Setiap bentuk punya tombol **Lihat** yang berpindah ke kemunculan berikutnya di dokumen; **Seragamkan** mengganti semua bentuk lain sekaligus (jamak/tunggal kata inti dan kapital di awal kalimat/heading dipertahankan; ikut *Track Changes* bila diaktifkan; teks di dalam field Zotero/Mendeley dilewati). Temuan merah = perlu diperbaiki (istilah kunci di judul/kata kunci/singkatan, salah ketik, singkatan ganda), kuning = perlu dicek, abu-abu = catatan (di bagian *Catatan lain*). **Jadikan komentar Word** menempelkan komentar berawalan `[Cek Sitasi · Istilah]` di setiap kemunculan yang perlu diubah (maks. 12 per temuan); temuan yang di-**Abaikan** (×) tidak ikut, diingat per naskah. Hasil istilah juga bisa ikut laporan keseluruhan di tab Laporan.

## Laporan komentar

Ada tiga cara membuat laporan, semuanya berupa komentar Word di lokasi temuan:

| Tombol | Isi | Prefiks komentar |
|---|---|---|
| **Laporan keseluruhan** (tab *Laporan*) | Validator (perlu diperbaiki, saran) + Metadata (DOI bermasalah, tanpa DOI, tahun di luar rentang, status Scopus) + Cek Template + Konsistensi istilah + **ringkasan seluruh pemeriksaan** di judul naskah — dalam satu dokumen/satu salinan | `[Cek Sitasi]` |
| **Laporan metadata** (tab *Metadata*) | DOI bermasalah, tanpa DOI, tahun, Scopus, ringkasan metadata | `[Cek Sitasi · Metadata]` |
| **Jadikan komentar Word** (tab *Template*) | Hasil cek template | `[Cek Sitasi · Template]` |
| **Jadikan komentar Word** (tab *Istilah*) | Temuan konsistensi istilah | `[Cek Sitasi · Istilah]` |

Setiap komentar berisi jenis temuan, alasannya, dan saran perbaikannya. Komentar Scopus ditempel di nama jurnal, komentar DOI di teks DOI-nya, komentar tahun di angka tahunnya. Setiap komentar disertai **sorotan warna** pada teksnya, dengan skema yang sama di semua laporan:

| Warna | Arti |
|---|---|
| 🟥 **Merah** | Perlu diperbaiki (Validator; Template "tidak sesuai") |
| 🟦 **Biru** (Pirus/Turquoise, biru muda dari palet sorotan Word) | Saran (Validator; Template "perlu dicek") |
| 🟨 **Kuning** | Metadata: DOI bermasalah, tanpa DOI, tahun di luar rentang, tidak ditemukan di Scopus / jurnal discontinued |

Sorotan "Blue" bawaan Word terlalu gelap untuk teks hitam, jadi biru memakai Pirus. Bila satu lokasi punya beberapa temuan, warnanya mengikuti yang terpenting (merah > kuning > biru). **Setiap komentar disorot**, termasuk komentar ringkasan di judul naskah: warnanya mengikuti temuan terberat di laporan (merah bila ada yang perlu diperbaiki, biru bila hanya saran, kuning untuk laporan metadata). Komentar yang dipindah ke luar field Zotero/Mendeley tetap disorot pada kata di sebelahnya, bukan di dalam field. Komentar ringkasan juga mencantumkan arti warnanya. Temuan di lokasi yang sama digabung dalam satu komentar (ringkasan selalu butir pertama); saran yang di-"Abaikan" tidak ikut. Sebelum laporan keseluruhan dibuat, Cek Template dijalankan, data Scopus dimuat, dan cek DOI CrossRef yang masih berjalan ditunggu, supaya laporannya lengkap.

Laporan keseluruhan **menggantikan** semua komentar Cek Sitasi yang ada (termasuk laporan per tab), jadi tidak ada komentar ganda; laporan per tab hanya mengganti komentar jenisnya sendiri.

| | Dokumen ini | Salinan berkomentar |
|---|---|---|
| Hasil | Komentar ditambahkan ke naskah yang terbuka; bisa dihapus lagi dengan **Hapus komentar Cek Sitasi** (komentar lain tidak tersentuh) | Salinan .docx berkomentar dibuka sebagai dokumen baru; naskah asli tidak diubah |
| Word yang didukung | WordApi 1.4 (Word 2021/365, Word di web) | Word 2016/2019/2021/365 di Windows & Mac |

Membuat laporan lagi akan mengganti komentar Cek Sitasi sebelumnya (tidak dobel). Komentar yang sudah ada di naskah (dari reviewer/penulis) dipertahankan, termasuk di salinan. Track Changes dimatikan sementara saat laporan dibuat agar sorotan tidak tercatat sebagai revisi.

## Naskah dengan Zotero / Mendeley / EndNote

Add-in memindai OOXML dokumen (sejak Word 2016) dan mengenali sitasi & daftar pustaka buatan **Zotero** (field dan mode bookmark), **Mendeley** (Desktop/Cite-O-Matic dan Mendeley Cite), **EndNote**, **Citavi**, **RefWorks**, dan fitur **Sitasi bawaan Word**. Bagian itu tidak pernah ditulis oleh add-in, karena perubahan langsung akan memutus field-nya atau ditimpa lagi saat pengelola sitasi melakukan *Refresh*:

- Saran pada sitasi/referensi terkelola tetap tampil (berlabel *Zotero*, *Mendeley*, …) tetapi tanpa tombol **Terima**, disertai cara memperbaikinya di pengelola sitasi tersebut. **Terima semua** melewatinya.
- **Urutkan daftar referensi**, **Nomori ulang**, dan **Konversi** diblokir bila daftar pustaka dikelola — gaya diganti lewat pengelola sitasinya (mis. Zotero → *Document Preferences*).
- **Tautan langsung** melewati field terkelola; gunakan **Salinan tertaut** (mesin versi web yang mempertahankan field).
- **Sisipkan ke daftar pustaka** dan **Pakai DOI ini** diganti petunjuk menambahkan item/DOI di pengelola sitasi.
- **Laporan komentar** tidak menyorot field dan tidak menempelkan komentar di dalamnya: komentar dipindah ke kata tepat sebelum/sesudah sitasi, atau ke judul daftar pustaka.
- Bila kode field sedang ditampilkan (Alt+F9), teks kode tidak dibaca sebagai sitasi dan panel mengingatkan untuk menyembunyikannya.

## Pencarian & verifikasi online

- CrossRef **tidak dijadikan acuan kebenaran**: perbedaan kecil (huruf kapital, subjudul, tahun terbit daring vs cetak, aksen nama) dianggap cocok. Hanya DOI yang tampaknya milik karya lain yang ditandai — tanpa penggantian otomatis.
- Sitasi yang tidak ada di daftar pustaka → **Cari referensi online** → **Sisipkan ke daftar pustaka** sudah terformat APA 7/IEEE/Harvard.
- Saat konversi, hanya data yang **belum ada** yang dilengkapi dari CrossRef.
- Status Scopus memakai `scopus_sources.json` / `scopus_proceedings.json` (data publik Elsevier yang sama dengan versi web). Dimuat dari repo add-in bila ada, kalau tidak dari situs cek-sitasi. Nama jurnal dicocokkan secara toleran ("The …", "&" vs "and", nama lama yang lebih panjang).

## Laporan konversi

Pratinjau konversi menampilkan **Perlu perhatian**: setiap entri yang tidak terbaca, entri yang gagal dibaca dengan benar, sitasi yang tidak cocok, dan entri yang perlu dicek — lengkap dengan alasannya dan tombol **Lihat**. Entri bermasalah tidak menghentikan konversi: entri itu dibiarkan apa adanya dan disorot kuning.

## Jenis saran yang dideteksi

**Sitasi di teks** — `and` vs `&` (APA: `&`; Harvard: `and`, juga di dalam kelompok sitasi), bentuk *et al.*, urutan alfabetis dalam satu kurung, sitasi tanpa referensi, nomor IEEE yang tidak ada, kelompok IEEE (`[2, 4]` → `[2], [4]`, `[5]-[6]` → `[5], [6]`), gaya campuran.

**Daftar pustaka** — tanda pisah en (`1-20` → `1–20`), penghubung penulis, format DOI (`doi:` → `https://doi.org/` untuk APA, `Available at:` untuk Harvard umum, `doi:` untuk Harvard Emerald), tanpa koma Oxford & inisial rapat (Harvard), tanda kutip judul & titik akhir IEEE, label `[n]`, urutan nama IEEE, cetak miring nama jurnal/volume/judul buku (dibaca langsung dari format Word), urutan alfabetis APA/Harvard (**Urutkan daftar referensi**), urutan kemunculan IEEE (**Nomori ulang otomatis**), referensi yang tidak disitasi.

Pengaman: saran tidak diterapkan otomatis bila akan menghilangkan kata dari referensi asli (mis. nama penulis yang gagal terbaca) — kartu menjelaskan bagian yang berisiko dan meminta perbaikan manual. Saat konversi, entri seperti itu ditulis apa adanya dan disorot kuning.

## Memasang

Add-in ini adalah halaman web statis yang di-host di GitHub Pages repo ini: `https://journal23abc-web.github.io/word-cek-sitasi/`.

1. Pastikan akar repo berisi `engine.js`, `bibliography-engine.js`, `converter-engine.js`, dan folder `word-addin/`. Tunggu GitHub Pages selesai memperbarui (± 1 menit).
2. Pasang `word-addin/manifest.xml` di Word:
   - **Word di web**: Beranda → **Add-in** → **Add-in Lainnya** → **Add-in Saya** → **Unggah Add-in Saya** → pilih `manifest.xml`.
   - **Word Windows**: taruh `manifest.xml` di folder bersama (mis. `\\NAMA-PC\addins`), daftarkan di *File → Opsi → Pusat Kepercayaan → Pengaturan Pusat Kepercayaan → Katalog Add-in Tepercaya* (centang *Tampilkan di Menu*), mulai ulang Word, lalu *Sisipkan → Add-in Saya → Folder Bersama*.
   - **Word Mac**: salin `manifest.xml` ke `~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` (buat foldernya bila belum ada), mulai ulang Word, lalu *Sisipkan → Add-in Saya*.
3. Tombol **Cek Sitasi** muncul di tab **Beranda**.

**Saat merilis pembaruan**: ganti nilai `?v=…` (dan `cek-sitasi-version`) di `word-addin/taskpane.html`. Word dan GitHub Pages menyimpan skrip di cache (GitHub Pages ±10 menit), jadi tanpa nomor versi baru panel bisa tetap menjalankan skrip lama. Versi yang sedang berjalan tampil di **Pengaturan** panel. Setelah unggah, tunggu beberapa menit lalu tutup-buka panel (atau mulai ulang Word).

Host lain: `node word-addin/tools/make-manifest.js https://alamat-anda/ manifest.xml` (alamat = akar repo, wajib HTTPS).

### Mencoba di komputer sendiri (localhost)

```
npx office-addin-dev-certs install      # sekali saja, membuat sertifikat HTTPS lokal
node word-addin/tools/serve.js          # https://localhost:3000
```
Lalu pasang `word-addin/manifest.localhost.xml` dengan cara yang sama seperti di atas.

### Demo tanpa Word

Buka `word-addin/demo.html` (lewat server mana pun, mis. GitHub Pages atau `serve.js`). Halaman ini menampilkan dokumen tiruan di kiri dan panel add-in di kanan, dengan contoh naskah APA 7, IEEE, Harvard (umum), dan Harvard (Emerald). Semua tombol berfungsi pada dokumen tiruan itu.

## Kompatibilitas

| Kemampuan | Butuh | Catatan |
|---|---|---|
| Validator, Konversi, Terima saran | WordApi 1.3 | Word 2016+ / Microsoft 365 / Word di web / Mac |
| Tautan langsung di dokumen, Track Changes | WordApi 1.4 | Word 2021 / Microsoft 365 / Word di web (Word lama: mode kompatibilitas) |
| Tautan lewat salinan tertaut | WordApi 1.3 + File API | Word 2016+ di Windows & Mac |
| Periksa otomatis saat mengetik | WordApi 1.6 | Versi lama: diperiksa ulang saat pindah kursor |
| Garis bawah saran di dokumen + menu Terima di popup | WordApi 1.7 / 1.8 | Hanya Word dengan langganan Microsoft 365; versi lain cukup lewat panel |
| Cek istilah | WordApi 1.1 + File API | Sama dengan cek template; Seragamkan memakai pencarian Word (WordApi 1.1) |
| Cek template | WordApi 1.1 + File API | Jumlah halaman dari tata letak Word butuh WordApiDesktop 1.2 (Microsoft 365 desktop); selain itu dari statistik file |
| Laporan komentar langsung di dokumen | WordApi 1.4 | Word 2021 / Microsoft 365 / Word di web; Word lama: salinan berkomentar |

## Privasi

Teks naskah diproses di perangkat Anda. Saat **cek online** aktif (bisa dimatikan di *Setelan*), hanya judul/penulis/tahun/DOI referensi yang dikirim ke `api.crossref.org`.

## Struktur

```
word-addin/
  manifest.xml, manifest.localhost.xml   manifest add-in (dibuat oleh tools/make-manifest.js)
  taskpane.html / .css / .js             UI panel
  addin-core.js                          logika murni: struktur dokumen, saran, rencana tautan/konversi, metadata, CrossRef
  citation-managers.js                   deteksi & perlindungan Zotero/Mendeley/EndNote (pemindai OOXML murni)
  report-core.js                         laporan komentar: lokasi, warna, teks komentar
  docx-commenter.js                      menulis laporan komentar ke salinan .docx
  docx-reader.js                         model dokumen dari OOXML (tabel, kotak teks, catatan, header/footer, nomor halaman)
  template-core.js                       cek template: hitung kata ala Word, How to cite, kata kunci
  term-core.js                           cek konsistensi istilah, nama variabel, singkatan, ejaan UK/US, sinonim
  docx-linker.js                         penautan lewat file .docx memakai link-engine.js versi web
  vendor/jszip.min.js                    JSZip 3.10.1 (MIT) — sama dengan versi web
  word-bridge.js                         semua panggilan Office.js (baca, cari, ganti, bookmark, anotasi)
  mock-bridge.js, demo.html              mode demo tanpa Word
  commands.html                          function file untuk tombol ribbon
  assets/                                ikon
  tools/                                 make-manifest.js, serve.js
  test/addin-core.test.js                tes Node (npm test)
  test/citation-managers.test.js         tes Node: Zotero/Mendeley & laporan komentar
  test/template.test.js                  tes Node: cek template (naskah contoh di test/fixtures/, tidak ikut repo)
  test/term.test.js                      tes Node: cek konsistensi istilah (naskah sintetis EN/ID + contoh di test/fixtures/)
```

## Keterbatasan

- Sama seperti versi web: deteksi berbasis pola teks. Selalu baca saran sebelum menerima.
- Sitasi/referensi yang dikelola Zotero/Mendeley/EndNote hanya dilaporkan, tidak diubah (lihat di atas). Perbaikannya dilakukan di pengelola sitasinya.
- Konversi menulis ulang paragraf daftar pustaka (cetak miring dipertahankan sesuai gaya target; format karakter lain di dalam entri tidak dibawa).
- Hasil CrossRef bergantung pada keterindeksan sumber; "tidak ditemukan" bukan berarti referensinya salah.
