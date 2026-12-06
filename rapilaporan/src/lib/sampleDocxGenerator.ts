import JSZip from "jszip";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function escXml(raw: string): string {
  return raw
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function makePara(
  text: string,
  opts?: {
    style?: string;
    jc?: "left" | "center" | "right" | "both";
    font?: string;
    sizeHalfPt?: number;
    bold?: boolean;
    color?: string;
    line?: number;
    after?: number;
    before?: number;
    firstLine?: number;
    pageBreakAfter?: boolean;
  }
): string {
  const font = opts?.font ?? "Calibri";
  const sz = opts?.sizeHalfPt ?? 22;
  const jc = opts?.jc ?? "left";
  const line = opts?.line ?? 240;
  const after = opts?.after ?? 200;
  const before = opts?.before ?? 0;

  const pPrParts: string[] = [];
  if (opts?.style) pPrParts.push(`<w:pStyle w:val="${opts.style}"/>`);
  pPrParts.push(
    `<w:spacing w:before="${before}" w:after="${after}" w:line="${line}" w:lineRule="auto"/>`
  );
  if (opts?.firstLine !== undefined) {
    pPrParts.push(`<w:ind w:firstLine="${opts.firstLine}"/>`);
  }
  pPrParts.push(`<w:jc w:val="${jc}"/>`);

  const rPrParts: string[] = [
    `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/>`,
    `<w:sz w:val="${sz}"/>`,
    `<w:szCs w:val="${sz}"/>`,
  ];
  if (opts?.bold) rPrParts.push("<w:b/>");
  if (opts?.color) rPrParts.push(`<w:color w:val="${opts.color}"/>`);

  const brRun = opts?.pageBreakAfter ? `<w:r><w:br w:type="page"/></w:r>` : "";
  return `<w:p><w:pPr>${pPrParts.join("")}</w:pPr><w:r><w:rPr>${rPrParts.join("")}</w:rPr><w:t xml:space="preserve">${escXml(text)}</w:t></w:r>${brRun}</w:p>`;
}

/**
 * Menghasilkan file .docx contoh yang sengaja berantakan secara client-side
 * untuk mendemonstrasikan Audit Format, Quality Checks, Auto-Fix, dan Edit Cepat dalam 1 klik.
 */
export async function generateSampleMessyReportFile(): Promise<File> {
  const zip = new JSZip();

  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-package.styles+xml"/></Types>`
  );

  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );

  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
  );

  zip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="200"/><w:jc w:val="left"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:color w:val="365F91"/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:color w:val="365F91"/><w:sz w:val="26"/></w:rPr></w:style></w:styles>`
  );

  // Margin sengaja salah (2 cm = 1134 twip semua sisi) & campuran font/warna/spasi/placeholder/sitasi
  const bodyBlocks: string[] = [
    // Cover dengan tahun dummy 202X
    makePara("LAPORAN PENELITIAN AKADEMIK", {
      jc: "center",
      font: "Calibri",
      sizeHalfPt: 32,
      bold: true,
      after: 240,
    }),
    makePara("PERANCANGAN SISTEM INFORMASI MONITORING KINERJA BERBASIS WEB", {
      jc: "center",
      font: "Calibri",
      sizeHalfPt: 28,
      bold: true,
      after: 720,
    }),
    makePara("Disusun oleh:", { jc: "center", font: "Calibri", sizeHalfPt: 22, after: 120 }),
    makePara("Mahasiswa Contoh (NIM: 211600001)", {
      jc: "center",
      font: "Calibri",
      sizeHalfPt: 24,
      bold: true,
      after: 720,
    }),
    makePara("PROGRAM STUDI SISTEM INFORMASI", {
      jc: "center",
      font: "Calibri",
      sizeHalfPt: 24,
      bold: true,
      after: 120,
    }),
    makePara("Tahun 202X", {
      jc: "center",
      font: "Calibri",
      sizeHalfPt: 24,
      bold: true,
      after: 240,
      pageBreakAfter: true,
    }),

    // Daftar Isi placeholder
    makePara("DAFTAR ISI", {
      style: "Heading1",
      jc: "left",
      font: "Calibri",
      sizeHalfPt: 26,
      bold: true,
      color: "365F91",
      after: 180,
    }),
    makePara("BAB 1 PENDAHULUAN\t1", { font: "Calibri", sizeHalfPt: 22, after: 80 }),
    makePara("1.1 Latar Belakang\t1", { font: "Calibri", sizeHalfPt: 22, after: 80 }),
    makePara("1.2 Rumusan Masalah\t2", { font: "Calibri", sizeHalfPt: 22, after: 80 }),
    makePara("1.3 Tujuan\t2", { font: "Calibri", sizeHalfPt: 22, after: 80 }),
    makePara("BAB 2 LANDASAN TEORI\t3", {
      font: "Calibri",
      sizeHalfPt: 22,
      after: 240,
      pageBreakAfter: true,
    }),

    // BAB 1 PENDAHULUAN (font campuran, warna biru #365F91, ukuran salah, catatan & placeholder tertinggal)
    makePara("BAB 1 PENDAHULUAN", {
      style: "Heading1",
      jc: "left",
      font: "Arial",
      sizeHalfPt: 26,
      bold: true,
      color: "365F91",
      after: 180,
    }),
    makePara("1.1 Latar Belakang", {
      style: "Heading2",
      jc: "left",
      font: "Calibri",
      sizeHalfPt: 26,
      bold: true,
      color: "365F91",
      after: 140,
    }),
    makePara(
      "Transformasi digital di lingkungan perguruan tinggi menuntut pengelolaan informasi akademik yang terstruktur, transparan, dan akurat. Menurut Kadir (2018), pemanfaatan sistem berbasis komputer mampu meningkatkan ketepatan pengolahan data organisasi secara menyeluruh.",
      {
        jc: "left",
        font: "Calibri",
        sizeHalfPt: 22,
        line: 240,
        after: 220,
      }
    ),
    makePara("Catatan: hapus paragraf ini sebelum dikumpulkan", {
      jc: "left",
      font: "Arial",
      sizeHalfPt: 22,
      line: 240,
      after: 180,
    }),
    makePara("1.2 Rumusan Masalah", {
      style: "Heading2",
      jc: "left",
      font: "Arial",
      sizeHalfPt: 26,
      bold: true,
      color: "365F91",
      after: 140,
    }),
    makePara(
      "Bagaimana merancang antarmuka dashboard monitoring agar pengguna dapat memantau status pengajuan serta mengevaluasi kendala operasional secara efisien dalam satu alur kerja terpadu?",
      {
        jc: "right",
        font: "Arial",
        sizeHalfPt: 26,
        line: 276,
        after: 180,
      }
    ),
    makePara("[Sisipkan gambar diagram alur di sini]", {
      jc: "center",
      font: "Calibri",
      sizeHalfPt: 22,
      line: 240,
      after: 180,
    }),
    makePara("1.3 Tujuan", {
      style: "Heading2",
      jc: "left",
      font: "Calibri",
      sizeHalfPt: 26,
      bold: true,
      color: "365F91",
      after: 140,
    }),
    makePara(
      "Penelitian ini bertujuan menghasilkan rancangan modul pemantauan dokumen akademik yang konsisten sesuai panduan penulisan ilmiah kampus.",
      {
        jc: "left",
        font: "Calibri",
        sizeHalfPt: 22,
        line: 240,
        after: 240,
      }
    ),

    // BAB 2 LANDASAN TEORI (2 sitasi: Laudon cocok, Pressman tidak ada di Daftar Pustaka)
    makePara("BAB 2 LANDASAN TEORI", {
      style: "Heading1",
      jc: "left",
      font: "Calibri",
      sizeHalfPt: 26,
      bold: true,
      color: "365F91",
      after: 180,
    }),
    makePara(
      "Sistem informasi manajemen berfungsi mengintegrasikan pengumpulan, penyimpanan, dan distribusi informasi guna mendukung pengambilan keputusan manajerial (Laudon & Laudon, 2007). Selain itu, penerapan rekayasa perangkat lunak yang terdisiplin diperlukan agar kualitas aplikasi tetap terjaga selama siklus pengembangan (Pressman & Maxim, 2020).",
      {
        jc: "left",
        font: "Arial",
        sizeHalfPt: 22,
        line: 240,
        after: 240,
      }
    ),

    // DAFTAR PUSTAKA (urutan A-Z sengaja kacau + Sommerville belum disitasi di teks)
    makePara("DAFTAR PUSTAKA", {
      style: "Heading1",
      jc: "left",
      font: "Calibri",
      sizeHalfPt: 26,
      bold: true,
      color: "365F91",
      after: 180,
    }),
    makePara(
      "Kadir, A. (2018). Pengenalan Sistem Informasi Edisi Revisi. Andi Offset.",
      { jc: "left", font: "Calibri", sizeHalfPt: 22, line: 240, after: 140 }
    ),
    makePara(
      "Sommerville, I. (2021). Software Engineering (10th ed.). Pearson Education.",
      { jc: "left", font: "Calibri", sizeHalfPt: 22, line: 240, after: 140 }
    ),
    makePara(
      "Laudon, K. C., & Laudon, J. P. (2007). Management Information Systems: Managing the Digital Firm (10th ed.). Prentice Hall.",
      { jc: "left", font: "Calibri", sizeHalfPt: 22, line: 240, after: 140 }
    ),
  ];

  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${bodyBlocks.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/></w:sectPr></w:body></w:document>`
  );

  const blob = await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  return new File([blob], "Contoh_Laporan_Berantakan.docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}
