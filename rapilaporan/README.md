# RapiLaporan

Aplikasi Next.js untuk audit format, koreksi otomatis, parafrase akademik, pemeriksaan kemiripan, dan deteksi indikasi teks AI pada dokumen `.docx`.

## Ringkas fitur

- Audit format dan preset akademik.
- Ekstraksi aturan dari template `.docx`.
- Perbaikan OOXML, undo/redo, pratinjau, dan ekspor PDF/DOCX.
- Parafrase akademik, humanisasi, dan bahasa Inggris akademik.
- Pemeriksaan kemiripan internal dan pembanding.
- Analisis stilometri untuk indikasi teks AI.
- Chatbot/asisten laporan berbasis konteks dokumen.

## Mulai

Persyaratan: Node.js 20+.

```bash
npm install
npm run dev
```

Buka `http://localhost:3000`.

## Build dan pemeriksaan

```bash
npm run build
npm start
npm run lint
npm test
npm run eval:ai
```

Untuk evaluasi AI live:

```bash
npm run eval:ai -- --live
```

## Environment variable

Fitur AI dapat dikonfigurasi dari `.env.local`, `.env`, atau `.env` di direktori induk proyek.

```dotenv
GEMINI_API_KEY=your_api_key
# GEMINI_API_KEYS=key_1,key_2
# GEMINI_API_TIER=free
# GEMINI_STRUCTURAL_MODEL=gemini-3.7-flash
# GEMINI_BATCH_MODEL=gemini-3.5-flash-lite
# GEMINI_USE_VERTEX=true
# NEXT_PUBLIC_FEEDBACK_URL=https://example.com/feedback
```

Gunakan `GEMINI_API_KEYS` untuk rotasi beberapa key. Jangan commit kredensial atau file environment yang berisi secret.

## Route

- `/`: format checker dan auto-fix.
- `/parafrase`: parafrase akademik.
- `/plagiarisme`: pemeriksaan kemiripan.
- `/detektor-ai`: deteksi indikasi teks AI.

## Struktur source

```text
src/
├── app/         Route halaman dan API
├── components/  Komponen UI
├── context/     State workspace lintas route
├── lib/         Engine DOCX, preset, PDF, dan analisis
└── types/       Tipe data bersama
```

## Catatan penggunaan

Dokumen diproses melalui browser dan layanan Next.js. Hasil deteksi AI atau plagiarisme bersifat indikatif dan tetap memerlukan peninjauan manusia.
