---
name: docx-academic-formatter
description: "Standar teknis OOXML (.docx) dan aturan validasi untuk auto-formatter dan format-checker laporan akademik, jurnal konferensi, dan standar internasional (14 preset)."
---

# DOCX Academic Formatter Standards & Invariants

Skill ini menjaga agar output `.docx` hasil auto-formatting benar-benar layak cetak/submit tanpa merusak struktur dokumen asli.

## 1. Non-Negotiable OOXML Invariants

Setiap modifikasi pada `word/document.xml`, `word/styles.xml`, dan `word/header*.xml` / `word/footer*.xml` WAJIB memenuhi invariant berikut:

1. **State Machine Tidak Boleh Bocor dari Tabel (`<w:tbl>`):**
   - Teks di dalam sel tabel (`<w:tc>`) TIDAK BOLEH memengaruhi state/zona paragraf body di luar tabel (mis. kemunculan teks `"Bab I"`–`"Bab VI"` di Tabel Sistematika Penulisan atau Daftar Isi tidak boleh mengacaukan pelacakan bab utama).
   - Klasifikasi paragraf body harus selalu beroperasi pada direct children `<w:body>/<w:p>` secara terpisah dari `<w:body>/<w:tbl>`.
2. **Heading Detection Harus Konsisten di Seluruh Dokumen:**
   - Pola `BAB [IVXLCDM0-9]+` beserta baris judul bab tepat di bawahnya (mis. `PROFIL PERUSAHAAN`, `PERMASALAHAN DAN PEMBAHASAN SOLUSI`) WAJIB selalu terdeteksi sebagai `Heading1` hingga akhir dokumen, tidak peduli berapa banyak tabel, gambar, atau page break yang dilewati.
   - Judul bagian top-level non-bab (`LEMBAR PENGESAHAN`, `ABSTRAK`, `ABSTRACT`, `KATA PENGANTAR`, `DAFTAR ISI`, `DAFTAR TABEL`, `DAFTAR GAMBAR`, `DOKUMENTASI`, `LAMPIRAN`, `DAFTAR PUSTAKA`, `REFERENCES`) wajib terdeteksi konsisten sebagai `Heading1` (kecuali judul surat/lampiran khusus yang berada di halaman scan).
   - Subbab bernomor hierarkis:
     - `^\d+\.\d+\s+` -> `Heading2`
     - `^\d+\.\d+\.\d+\s+` -> `Heading3`
     - `^\d+\.\d+\.\d+\.\d+\s+` -> `Heading4`
   - **Larangan Keras:** Paragraf heading (`H1`–`H4`) TIDAK BOLEH pernah mendapat `firstLine` indent body (seperti `1.0 cm` / `1.27 cm`) dan TIDAK BOLEH berubah alignment menjadi `both` (`JUSTIFY`).
3. **Cover Page Preservation (Zona Sampul):**
   - Semua paragraf sebelum page break/heading pertama (`LEMBAR PENGESAHAN`, `ABSTRAK`, `KATA PENGANTAR`, atau `BAB I`) masuk zona `COVER`.
   - Pada zona `COVER`: pertahankan proporsi spasi vertikal (`space_before` / `space_after`), status `bold` pada judul/nama/NIM/institusi, dan alignment `CENTER`. Jangan timpa jarak antarblok sampul menjadi spasi body (2–5 pt).
4. **Daftar Isi (TOC) & Tabel Non-Data:**
   - Jangan memangkas (`trim()`) leading spaces atau menghapus `left_indent` pada tabel/paragraf Daftar Isi jika itu merepresentasikan hierarki subbab (`1.1`, `1.2.1`). Konversi spasi awal menjadi `w:ind w:left` yang terukur atau pertahankan struktur indentasinya.
   - Seluruh tabel akademik menggunakan spasi tunggal (`1.0x`) dan `firstLine="0"`.
5. **Caption & Gambar:**
   - Caption (`Tabel X.Y ...`, `Gambar X.Y ...`, `Table X ...`, `Figure X ...`, serta caption ber-kurung seperti `(Dokumentasi ...)`) wajib `firstLine="0"`, tidak diperlakukan sebagai body paragraph.
   - Jangan menghapus atau mengubah proporsi gambar/scan dokumen resmi (Lembar Pengesahan, Surat Pengantar, Absensi).
6. **Penomoran Halaman & Section Breaks (`<w:sectPr>`):**
   - Untuk preset **Kampus (Skripsi / TA / Magang / Tesis / PKM)**:
     - Section 1 (Cover): tanpa nomor halaman (`titlePg` / suppressed).
     - Section 2 (Bagian Awal: Pengesahan s.d. Daftar Isi/Tabel/Gambar): angka Romawi kecil (`lowerRoman`, mulai `i` atau `ii` sesuai posisi setelah cover), posisi tengah bawah.
     - Section 3 (Isi: BAB I s.d. Daftar Pustaka/Lampiran): angka Arab (`decimal`, mulai `1`), halaman awal BAB di tengah bawah (`differentFirstPage`), halaman lanjutan di kanan atas (atau konsisten tengah bawah sesuai aturan preset).
   - Untuk preset **Jurnal 2 Kolom (IEEE, ACM, Sinta)**:
     - Blok Judul, Penulis, Afiliasi tetap **1 kolom**, lalu gunakan *Continuous Section Break* (`<w:type w:val="continuous"/>`) sebelum masuk ke layout **2 kolom** (`<w:cols w:num="2" w:space="..."/>`). Jangan memaksa judul/abstrak ikut terbelah 2 kolom jika template aslinya 1 kolom di bagian atas.
7. **Daftar Pustaka / References:**
   - Wajib *hanging indent* (`w:left="720"` `w:hanging="720"` untuk 0.5 inci / 1.27 cm) dengan `firstLine` tidak aktif.
   - Spasi mengikuti preset (umumnya `1.0x` atau `1.15x` untuk Kampus/Chicago, `2.0x` untuk APA 7th/MLA 9th).

## 2. Matriks 14 Preset Resmi

| Kategori | Preset | Kertas | Kolom | Margin (T-B-L-R cm) | Font & Body | Spasi Body | Alignment Body | Catatan Khusus |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| Kampus | Skripsi / TA / Magang (4-4-3-3) | A4 | 1 | 4 - 3 - 4 - 3 | TNR 12pt | 1.5 | Justify | H1 14pt bold center, pageBreakBefore |
| Kampus | Skripsi / Tesis Spasi Ganda | A4 | 1 | 4 - 3 - 4 - 3 | TNR 12pt | 2.0 | Justify | H1 14pt bold center, pageBreakBefore |
| Kampus | Laporan Praktikum & UAS (3-3-3-3) | A4 | 1 | 3 - 3 - 3 - 3 | TNR 12pt | 1.5 | Justify | H1 14pt/12pt bold |
| Kampus | Proposal PKM Kemdikbud (3-4-3-3) | A4 | 1 | 3 - 3 - 4 - 3 | TNR 12pt | 1.15 | Justify | Kiri 4 cm, sisi lain 3 cm |
| Kampus | Laporan Teknis / Perusahaan | A4 | 1 | 2.54 semua | Calibri 11pt | 1.15 | Justify/Left | Clean corporate hierarchy |
| Jurnal | IEEE Conference | A4 | 2 | 1.9 - 4.3 - 1.43 - 1.43 | TNR 10pt | 1.0 | Justify | Title 1 kolom -> continuous break -> 2 kolom |
| Jurnal | ACM Conference SIGCONF | US Letter | 2 | 1.9 - 2.54 - 1.9 - 1.9 | TNR 9pt | 1.0 | Justify | Title 1 kolom -> continuous break -> 2 kolom |
| Jurnal | Springer LNCS | A4 | 1 | 5.2 - 5.2 - 4.4 - 4.4 | TNR 10pt | 1.0 | Justify | First paragraph after heading no-indent |
| Jurnal | IOP Conference Series (JPCS/EES) | A4 | 1 | 4.0 - 2.7 - 2.5 - 2.5 | TNR 11pt | 1.0 | Justify | Heading rata kiri, bold |
| Jurnal | Elsevier Journal Manuscript | A4 | 1 | 2.54 semua | TNR 12pt | 2.0 | Left/Justify | 0pt after paragraph |
| Jurnal | Artikel Jurnal Nasional / Sinta | A4 | 2 | 2.5 semua | TNR 11pt | 1.15 | Justify | Title/Abstrak 1 kolom -> continuous break -> 2 kolom |
| Internasional | APA 7th Edition | US Letter | 1 | 2.54 semua | TNR 12pt | 2.0 | Left | 0pt after, firstLine 1.27cm, page number kanan atas |
| Internasional | MLA 9th Edition | US Letter | 1 | 2.54 semua | TNR 12pt | 2.0 | Left | 0pt after, firstLine 1.27cm, Works Cited hanging |
| Internasional | Chicago / Turabian | US Letter | 1 | 2.54 semua | TNR 12pt | 2.0 | Left | 0pt after, Bibliography/Ref spasi 1.0x + hanging |

## 3. Verification Checklist (Wajib Sebelum Selesai)

Setiap perbaikan engine WAJIB diuji terhadap dokumen panjang multi-bab (yang memuat Cover, Surat Scan, Daftar Isi berbentuk tabel, BAB I–VI, tabel di tengah bab, gambar, Lampiran, dan Daftar Pustaka) dan memverifikasi langsung via parsing XML output:
- Semua `BAB I`..`BAB N` + judul babnya memiliki `w:pStyle="Heading1"`, `w:jc="center"`, ukuran font H1 preset, dan `firstLine=0`.
- Semua subbab `X.Y` (`Heading2`) dan `X.Y.Z` (`Heading3`) memiliki `w:jc="left"` dan `firstLine=0`.
- Tidak ada teks di `COVER` yang spacing vertikalnya runtuh atau kehilangan bold.
- Hierarki indentasi `DAFTAR ISI` tetap terjaga.
- Nomor halaman otomatis (`PAGE` field) terpasang sesuai section (atau sesuai preset).
- Build TypeScript & ESLint lulus tanpa error (`npm run lint && npm run build`).