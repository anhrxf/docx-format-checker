# DOCX Format Checker

Aplikasi berbasis Next.js untuk memeriksa dan memperbaiki format dokumen akademik `.docx`. Proyek ini membantu mengaudit aturan format kampus, memperbaiki tata letak melalui OOXML, melihat pratinjau dokumen, serta memberikan alat pendukung penulisan akademik.

## Fitur utama

- **Audit format dokumen**
  - Memeriksa margin, ukuran kertas, font, spasi, indentasi, alignment, heading, tabel, daftar pustaka, dan nomor halaman.
  - Mendukung preset format bawaan serta aturan khusus yang diekstrak dari dokumen template.
- **Perbaikan otomatis**
  - Menjalankan koreksi format secara deterministik langsung pada struktur OOXML.
  - Mendukung undo/redo untuk perubahan paragraf dan pengunduhan hasil `.docx`.
- **Pratinjau dokumen**
  - Menampilkan dokumen sebelum dan sesudah koreksi.
  - Mendukung ekspor/printer PDF dari dokumen hasil proses.
- **Preset dan template**
  - Menggunakan preset format akademik yang tersedia.
  - Membaca template `.docx` untuk menurunkan aturan format yang akan diterapkan.
- **Analisis berbantuan AI**
  - Audit semantik, koreksi istilah asing, pendeteksian placeholder, dan verifikasi hasil perbaikan.
  - Integrasi Gemini dapat dikonfigurasi melalui environment variable.
- **Parafrase akademik**
  - Menulis ulang teks formal, ringkas, humanisasi, maupun format akademik bahasa Inggris.
- **Deteksi kemiripan dan AI**
  - Pemeriksaan duplikasi internal dan teks pembanding.
  - Analisis pola stilometri untuk mengestimasi indikasi teks yang ditulis atau diparafrasekan AI.
- **Asisten laporan**
  - Chatbot konteks laporan dan bantuan pertanyaan sidang melalui workspace yang sama.

> Deteksi AI dan plagiarisme bersifat indikatif. Hasil perlu ditinjau oleh dosen atau penguji dan tidak boleh dijadikan satu-satunya dasar keputusan akademik.

## Struktur proyek

```text
docx-format-checker/
├── README.md
├── rapilaporan/              # Aplikasi Next.js utama
│   ├── src/app/              # Route dan API
│   ├── src/components/       # Komponen UI
│   ├── src/lib/              # Mesin DOCX, preset, PDF, dan analisis
│   ├── src/context/          # State workspace lintas halaman
│   ├── scripts/              # Evaluasi AI
│   └── tests/                # Regression dan synthetic fixtures
└── test/fixtures/            # Contoh dokumen DOCX untuk pengujian
```

## Persyaratan

- Node.js 20 atau yang lebih baru
- npm (atau pnpm/yarn/bun)
- Gemini API key jika ingin menggunakan fitur analisis AI berbasis Gemini

## Menjalankan aplikasi

```bash
cd rapilaporan
npm install
npm run dev
```

Buka `http://localhost:3000`.

Untuk menjalankan versi produksi:

```bash
cd rapilaporan
npm run build
npm start
```

## Konfigurasi environment

Aplikasi dapat mencari environment variable dari `rapilaporan/.env.local`, `rapilaporan/.env`, atau `.env` pada direktori induk proyek.

```dotenv
# API key tunggal
GEMINI_API_KEY=your_api_key

# Alternatif rotasi beberapa API key, dipisahkan koma
# GEMINI_API_KEYS=key_1,key_2,key_3

# Opsional: frekuensi dan pemilihan model
# GEMINI_API_TIER=free
# GEMINI_STRUCTURAL_MODEL=gemini-3.7-flash
# GEMINI_BATCH_MODEL=gemini-3.5-flash-lite
# GEMINI_USE_VERTEX=true

# Opsional: tautan umpan balik yang ditampilkan aplikasi
# NEXT_PUBLIC_FEEDBACK_URL=https://example.com/feedback
```

Jangan memasukkan API key ke kode sumber atau commit file `.env` yang berisi kredensial.

## Route aplikasi

| Route | Fungsi |
| --- | --- |
| `/` | Audit format, rapikan dokumen, preset, template, dan pratinjau |
| `/parafrase` | Parafrase dan penulisan ulang akademik |
| `/plagiarisme` | Pemeriksaan kemiripan dan duplikasi |
| `/detektor-ai` | Deteksi indikasi teks AI dengan analisis stilometri |

## Perintah pengembangan

Jalankan perintah berikut dari direktori `rapilaporan`:

```bash
npm run dev       # Development server
npm run build     # Build production
npm start         # Menjalankan hasil build
npm run lint      # Pemeriksaan ESLint
npm test          # Regression test
npm run eval:ai   # Evaluasi pipeline analisis AI
```

Untuk evaluasi AI live:

```bash
npm run eval:ai -- --live
```

## Pengujian

Suite regression dijalankan melalui Node.js dan mencakup pemeriksaan fungsi audit, auto-fix, routing model, serta integrasi API:

```bash
cd rapilaporan
npm test
```

File `.docx` contoh tersedia di `test/fixtures/`.

## Teknologi

- Next.js 16 dan React 19
- TypeScript
- Tailwind CSS
- JSZip dan OOXML untuk manipulasi dokumen
- docx-preview untuk pratinjau
- jsPDF/html-to-image untuk ekspor PDF
- Gemini API untuk analisis AI opsional

