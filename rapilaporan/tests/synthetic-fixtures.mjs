// Synthetic OOXML fixtures reproducing real report and two-column journal structures

const TINY_PNG_BASE64 =
  "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

function esc(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function pXml(text, opts = {}) {
  const jc = opts.jc ? `<w:jc w:val="${opts.jc}"/>` : "";
  const spAttrs = [];
  if (opts.before !== undefined) spAttrs.push(`w:before="${opts.before}"`);
  if (opts.after !== undefined) spAttrs.push(`w:after="${opts.after}"`);
  if (opts.line !== undefined) {
    spAttrs.push(`w:line="${opts.line}" w:lineRule="auto"`);
  }
  const sp = spAttrs.length ? `<w:spacing ${spAttrs.join(" ")}/>` : "";
  const indAttrs = [];
  if (opts.left !== undefined) indAttrs.push(`w:left="${opts.left}"`);
  if (opts.firstLine !== undefined) indAttrs.push(`w:firstLine="${opts.firstLine}"`);
  if (opts.hanging !== undefined) indAttrs.push(`w:hanging="${opts.hanging}"`);
  const ind = indAttrs.length ? `<w:ind ${indAttrs.join(" ")}/>` : "";
  const pStyle = opts.pStyle ? `<w:pStyle w:val="${opts.pStyle}"/>` : "";
  const pPr = pStyle || sp || ind || jc ? `<w:pPr>${pStyle}${sp}${ind}${jc}</w:pPr>` : "";
  const rPr = `<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="${opts.sz ?? 22}"/><w:szCs w:val="${opts.sz ?? 22}"/>${opts.bold ? "<w:b/>" : ""}</w:rPr>`;
  return `<w:p>${pPr}<w:r>${rPr}<w:t xml:space="preserve">${esc(text)}</w:t></w:r></w:p>`;
}

function multiLinePara(lines, opts = {}) {
  const jc = opts.jc ? `<w:jc w:val="${opts.jc}"/>` : "";
  const spAttrs = [];
  if (opts.before !== undefined) spAttrs.push(`w:before="${opts.before}"`);
  if (opts.after !== undefined) spAttrs.push(`w:after="${opts.after}"`);
  if (opts.line !== undefined) spAttrs.push(`w:line="${opts.line}" w:lineRule="auto"`);
  const sp = spAttrs.length ? `<w:spacing ${spAttrs.join(" ")}/>` : "";
  const pPr = sp || jc ? `<w:pPr>${sp}${jc}</w:pPr>` : "";
  const rPr = `<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="${opts.sz ?? 24}"/><w:szCs w:val="${opts.sz ?? 24}"/>${opts.bold ? "<w:b/>" : ""}</w:rPr>`;
  const inner = lines
    .map((line, i) => `${i > 0 ? "<w:br/>" : ""}<w:t xml:space="preserve">${esc(line)}</w:t>`)
    .join("");
  return `<w:p>${pPr}<w:r>${rPr}${inner}</w:r></w:p>`;
}

function pageBreakPara() {
  return `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
}

function drawingPara(id = 1, name = "ScanImg", cx = 4572000, cy = 6096000) {
  return `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="${name}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
}

function baseStylesXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>
  </w:style>
</w:styles>`;
}

function buildPackageZip(JSZip, bodyInnerXml, withImage = true) {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${withImage ? '<Default Extension="png" ContentType="image/png"/>' : ""}
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  ${withImage ? '<Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>' : ""}
</Relationships>`
  );
  if (withImage) {
    zip.file("word/media/image1.png", Buffer.from(TINY_PNG_BASE64, "base64"));
  }
  zip.file("word/styles.xml", baseStylesXml());
  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${bodyInnerXml}
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
      <w:cols w:space="720"/>
    </w:sectPr>
  </w:body>
</w:document>`
  );
  return zip;
}

export async function createSyntheticMeidaDocx(JSZip) {
  const tocRows = [
    ["LAPORAN AKHIR KEGIATAN MAGANG", "i"],
    ["LEMBAR PENGESAHAN", "ii"],
    ["KATA PENGANTAR", "iii"],
    ["DAFTAR ISI", "iv"],
    ["BAB I PENDAHULUAN", "1"],
    ["   1.1 Latar Belakang", "1"],
    ["   1.2 Tujuan Magang", "3"],
    ["      1.2.1 Tujuan Umum", "3"],
    ["      1.2.2 Tujuan Khusus", "4"],
    ["   1.4 Sistematika Penulisan Laporan", "6"],
    ["BAB II PROFIL PERUSAHAAN", "8"],
    ["   2.1 Deskripsi Perusahaan", "8"],
    ["      2.1.1 Sejarah Berdirinya Perusahaan", "8"],
    ["   2.2 Visi dan Misi Perusahaan", "10"],
    ["      2.2.1 Visi", "10"],
    ["BAB III AKTIVITAS MAGANG", "15"],
    ["BAB IV PERMASALAHAN DAN PEMBAHASAN SOLUSI", "22"],
    ["BAB V KESIMPULAN DAN REKOMENDASI", "28"],
    ["BAB VI REFLEKSI DIRI", "32"],
    ["DOKUMENTASI", "35"],
    ["LAMPIRAN", "36"],
    ["DAFTAR PUSTAKA", "40"],
  ];
  const tocTbl = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="7000"/><w:gridCol w:w="1000"/></w:tblGrid>${tocRows
    .map(
      ([left, right]) =>
        `<w:tr><w:tc><w:tcPr><w:tcW w:w="7000" w:type="dxa"/></w:tcPr>${pXml(left, {
          bold: !left.startsWith(" "),
        })}</w:tc><w:tc><w:tcPr><w:tcW w:w="1000" w:type="dxa"/></w:tcPr>${pXml(right, {
          jc: "right",
        })}</w:tc></w:tr>`
    )
    .join("")}</w:tbl>`;

  const tbl11Rows = [
    ["Bab I", "Pendahuluan pada bab ini menguraikan latar belakang, tujuan, manfaat, dan sistematika penulisan laporan."],
    ["Bab II", "Profil perusahaan memuat sejarah berdirinya perusahaan, visi misi, dan struktur organisasi."],
    ["Bab III", "Aktivitas magang menjelaskan deskripsi kegiatan dan tantangan mahasiswa di lapangan."],
    ["Bab IV", "Permasalahan dan pembahasan solusi mengkaji kendala operasional dan solusi praktis."],
    ["Bab V", "Kesimpulan dan rekomendasi bagi pihak perusahaan, mahasiswa, dan kampus."],
    ["Bab VI", "Refleksi diri memaparkan pengalaman pengembangan diri selama program magang."],
  ];
  const tbl11 = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="6500"/></w:tblGrid>${tbl11Rows
    .map(
      ([c0, c1]) =>
        `<w:tr><w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${pXml(c0)}</w:tc><w:tc><w:tcPr><w:tcW w:w="6500" w:type="dxa"/></w:tcPr>${pXml(c1)}</w:tc></w:tr>`
    )
    .join("")}</w:tbl>`;

  const docTbl = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:tblBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="8000" w:type="dxa"/></w:tcPr>${drawingPara(
    3,
    "FotoDokumentasi"
  )}${pXml("(Dokumentasi proyek SD Sambiroto)", { jc: "center" })}</w:tc></w:tr></w:tbl>`;

  const parts = [
    // Cover [0..7]
    pXml("LAPORAN AKHIR KEGIATAN MAGANG", { jc: "center", bold: true, before: 240, after: 80, sz: 28 }),
    pXml("DI PERUSAHAAN CV. UTAMA JAYA PERKASA", { jc: "center", bold: true, before: 0, after: 720, sz: 28 }),
    drawingPara(1, "LogoKampus", 1800000, 1800000),
    pXml("Disusun oleh :", { jc: "center", bold: false, before: 240, after: 240 }),
    pXml("Meida Santika Putriasmi", { jc: "center", bold: true, before: 0, after: 40 }),
    pXml("2116 29313", { jc: "center", bold: true, before: 0, after: 960 }),
    pXml("PROGRAM STUDI S1 MANAJEMEN", { jc: "center", bold: true, before: 0, after: 40 }),
    pXml("2020", { jc: "center", bold: true, before: 0, after: 0 }),
    pageBreakPara(),

    // Front Matter
    pXml("LEMBAR PENGESAHAN", { jc: "center", bold: true, after: 240 }),
    drawingPara(2, "ScanPengesahan"),
    pageBreakPara(),
    pXml("KATA PENGANTAR", { jc: "center", bold: true, after: 240 }),
    pXml("Segala puji syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas selesainya laporan magang ini tepat pada waktunya dengan hasil yang memadai.", { jc: "left" }),
    pageBreakPara(),
    pXml("DAFTAR ISI", { jc: "center", bold: true, after: 240 }),
    tocTbl,
    pageBreakPara(),

    // BAB I + Tabel 1.1 Sistematika
    pXml("BAB I", { jc: "center", bold: true, after: 40 }),
    pXml("PENDAHULUAN", { jc: "center", bold: true, after: 240 }),
    pXml("1.1 Latar Belakang", { jc: "left", bold: true }),
    pXml("Sesuai program pendidikan akademik mahasiswa, kegiatan magang dilaksanakan untuk melatih kemampuan praktis di dunia kerja secara langsung.", { jc: "left" }),
    pXml("1.2 Tujuan Magang", { jc: "left", bold: true }),
    pXml("1.2.1 Tujuan Umum", { jc: "left", bold: true }),
    pXml("Membekali mahasiswa dengan wawasan manajemen operasional dan tata kelola perusahaan secara menyeluruh.", { jc: "left" }),
    pXml("1.4 Sistematika Penulisan Laporan", { jc: "left", bold: true }),
    pXml("Laporan aktivitas magang ini disusun berdasarkan sistematika penulisan sebagai berikut.", { jc: "left" }),
    pXml("Tabel 1.1 Sistematika Penulisan Laporan", { jc: "center", bold: true }),
    tbl11,
    pageBreakPara(),

    // BAB II - VI
    pXml("BAB II", { jc: "center", bold: true, after: 40 }),
    pXml("PROFIL PERUSAHAAN", { jc: "center", bold: true, after: 240 }),
    pXml("Pada bab ini penulis menjelaskan profil lengkap perusahaan tempat pelaksanaan kegiatan magang.", { jc: "left" }),
    pXml("2.1 Deskripsi Perusahaan", { jc: "left", bold: true }),
    pXml("2.1.1 Sejarah Berdirinya CV. Utama Jaya Perkasa", { jc: "left", bold: true }),
    pXml("Perusahaan ini didirikan pada tahun 2009 sebagai penyedia layanan jasa konstruksi baja ringan yang terus berkembang hingga sekarang.", { jc: "left" }),
    pXml("2.2.1 Visi", { jc: "left", bold: true }),
    pXml("Menjadi perusahaan konstruksi unggul dan tepercaya.", { jc: "left" }),
    pXml("2.4 Strategi Bisnis Perusahaan", { jc: "left", bold: true }),
    pXml("Strategi ekspansi jaringan kemitraan dijalankan untuk mendukung target pertumbuhan tahunan.", { jc: "left" }),
    pageBreakPara(),

    pXml("BAB III", { jc: "center", bold: true, after: 40 }),
    pXml("AKTIVITAS MAGANG", { jc: "center", bold: true, after: 240 }),
    pXml("3.1 Deskripsi Kegiatan Magang", { jc: "left", bold: true }),
    pXml("Kegiatan harian meliputi pencatatan transaksi keuangan, rekapitulasi penjualan, dan koordinasi tim proyek.", { jc: "left" }),
    pageBreakPara(),

    pXml("BAB IV", { jc: "center", bold: true, after: 40 }),
    pXml("PERMASALAHAN DAN PEMBAHASAN SOLUSI", { jc: "center", bold: true, after: 240 }),
    pXml("4.2 Saat Melakukan Pemasaran Jasa Konstruksi Baja Ringan", { jc: "left", bold: true }),
    pXml("Penulis melakukan pendekatan komunikasi persuasif untuk menjelaskan spesifikasi teknis material konstruksi.", { jc: "left" }),
    pageBreakPara(),

    pXml("BAB V", { jc: "center", bold: true, after: 40 }),
    pXml("KESIMPULAN DAN REKOMENDASI", { jc: "center", bold: true, after: 240 }),
    pXml("5.1 Kesimpulan", { jc: "left", bold: true }),
    pXml("Pelaksanaan magang memberikan pengalaman nyata dalam pengelolaan administrasi dan manajemen bisnis.", { jc: "left" }),
    pXml("5.2.1 Rekomendasi Bagi Perusahaan", { jc: "left", bold: true }),
    pXml("Perusahaan disarankan mendigitalisasi sistem arsip inventaris barang secara terintegrasi.", { jc: "left" }),
    pageBreakPara(),

    pXml("BAB VI", { jc: "center", bold: true, after: 40 }),
    pXml("REFLEKSI DIRI", { jc: "center", bold: true, after: 240 }),
    pXml("6.3 Memiliki Pengalaman Melayani Klien Secara Profesional", { jc: "left", bold: true }),
    pXml("Pengalaman interaksi pelanggan melatih kecerdasan emosional dan kedisiplinan kerja penulis.", { jc: "left" }),
    pageBreakPara(),

    // DOKUMENTASI + LAMPIRAN + DAFTAR PUSTAKA
    pXml("DOKUMENTASI", { jc: "center", bold: true, after: 240 }),
    docTbl,
    pageBreakPara(),

    pXml("LAMPIRAN", { jc: "center", bold: true, after: 240 }),
    pXml("Berikut adalah lampiran bukti aktivitas magang dan daftar hadir harian mahasiswa.", { jc: "left" }),
    multiLinePara(
      [
        "SEKOLAH TINGGI ILMU EKONOMI",
        "YAYASAN KELUARGA PAHLAWAN NEGARA YOGYAKARTA",
        "BUKU INDUK KEGIATAN MAGANG MAHASISWA",
      ],
      { jc: "center", bold: true, before: 360, after: 240, line: 312 }
    ),
    pXml("Daftar Hadir dan Kegiatan Magang (Halaman 1)", { jc: "center", bold: true }),
    drawingPara(4, "ScanAbsen1"),
    pageBreakPara(),

    pXml("DAFTAR PUSTAKA", { jc: "center", bold: true, after: 240 }),
    pXml("Ahmad Iqbal Fauzi. 2020. Penerapan Fungsi Actuating Dalam Manajemen Organisasi Modern. Yogyakarta: Pustaka Karya."),
    pXml("Rahmad Nurul Fauzi. 2016. Laporan Magang Kerja Manajemen Operasional Perusahaan. Surakarta: Penerbit Universitas."),
  ];

  const zip = buildPackageZip(JSZip, parts.join("\n"), true);
  return await zip.generateAsync({ type: "nodebuffer" });
}

export async function createSyntheticPaperDocx(JSZip) {
  const tableXml = `<w:tbl><w:tblPr><w:tblW w:w="4500" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2250"/><w:gridCol w:w="2250"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2250" w:type="dxa"/></w:tcPr>${pXml("Method", { bold: true })}</w:tc><w:tc><w:tcPr><w:tcW w:w="2250" w:type="dxa"/></w:tcPr>${pXml("Accuracy (%)", { bold: true })}</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:tcW w:w="2250" w:type="dxa"/></w:tcPr>${pXml("Baseline")}</w:tc><w:tc><w:tcPr><w:tcW w:w="2250" w:type="dxa"/></w:tcPr>${pXml("84.2")}</w:tc></w:tr><w:tr><w:tc><w:tcPr><w:tcW w:w="2250" w:type="dxa"/></w:tcPr>${pXml("Proposed")}</w:tc><w:tc><w:tcPr><w:tcW w:w="2250" w:type="dxa"/></w:tcPr>${pXml("96.8")}</w:tc></w:tr></w:tbl>`;

  const parts = [
    pXml("Automated Academic Document Formatting via OOXML Classification", { jc: "center", bold: true, sz: 28 }),
    pXml("Author One, Author Two", { jc: "center" }),
    pXml("Department of Computer Science, University Example", { jc: "center" }),
    pXml("Abstract", { jc: "center", bold: true }),
    pXml("This study proposes a deterministic structural classifier for Word OpenXML manuscripts covering academic theses and conference proceedings across fourteen international and local standards.", { jc: "left" }),
    pXml("Keywords: OOXML, Academic Formatting, Document Classification, IEEE, APA.", { jc: "left" }),
    pXml("1. Introduction", { jc: "left", bold: true }),
    pXml("Preparing camera-ready manuscripts requires adherence to strict typography rules, column specifications, margin tolerances, and consistent hierarchical headings throughout every section.", { jc: "left" }),
    pXml("Subsequent body paragraphs continue the scientific narrative across multiple paragraphs cleanly without losing alignment or indentation rules.", { jc: "left" }),
    pXml("2. Methodology and Evaluation", { jc: "left", bold: true }),
    pXml("2.1 Experimental Setup", { jc: "left", bold: true }),
    pXml("The evaluation corpus spans fourteen formatting presets verified directly at the underlying XML schema node level.", { jc: "left" }),
    pXml("Table 1. Classification Accuracy Comparison", { jc: "center", bold: true }),
    tableXml,
    pXml("References", { jc: "center", bold: true }),
    pXml("[1] J. Smith, Automated Document Parsing in OpenXML Environments, IEEE Trans. Document Eng., vol. 14, pp. 112-120, 2024."),
    pXml("[2] R. Doe, Deterministic Layout Normalization for Academic Publishing, ACM SIGDOC, pp. 45-52, 2025."),
  ];

  const zip = buildPackageZip(JSZip, parts.join("\n"), false);
  return await zip.generateAsync({ type: "nodebuffer" });
}

export async function createSyntheticCustomNumberedHeadingDocx(JSZip) {
  const heading = `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Tujuan</w:t></w:r></w:p>`;
  const numberedPara = (numId, text, bold = false) =>
    `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numId}"/></w:numPr></w:pPr><w:r><w:rPr>${bold ? "<w:b/>" : ""}</w:rPr><w:t>${esc(text)}</w:t></w:r></w:p>`;
  const longNumberedItem =
    "Penjelasan ini merupakan uraian panjang bernomor yang harus tetap menjadi item daftar biasa, bukan heading, meskipun nomor levelnya menyerupai penomoran subbab.";
  const body =
    pXml("BAB I PENDAHULUAN", { pStyle: "Heading1", bold: true }) +
    heading +
    pXml(
      "Penelitian ini bertujuan untuk mengembangkan sistem informasi yang mampu mendukung proses pengelolaan data secara lebih terstruktur dan konsisten."
    ) +
    numberedPara("10", "Poin utama", true) +
    numberedPara("9", "Item non-bold") +
    numberedPara("9", longNumberedItem, true);
  const zip = buildPackageZip(JSZip, body, false);
  const contentTypes = await zip.file("[Content_Types].xml").async("text");
  zip.file(
    "[Content_Types].xml",
    contentTypes.replace(
      "</Types>",
      '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>'
    )
  );
  const documentRels = await zip.file("word/_rels/document.xml.rels").async("text");
  zip.file(
    "word/_rels/document.xml.rels",
    documentRels.replace(
      "</Relationships>",
      '<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>'
    )
  );
  zip.file(
    "word/numbering.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="7">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1.4.1"/>
      <w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>
    </w:lvl>
  </w:abstractNum>
  <w:abstractNum w:abstractNumId="8">
    <w:lvl w:ilvl="0">
      <w:start w:val="1"/>
      <w:numFmt w:val="decimal"/>
      <w:lvlText w:val="%1."/>
    </w:lvl>
  </w:abstractNum>
  <w:num w:numId="9"><w:abstractNumId w:val="7"/></w:num>
  <w:num w:numId="10"><w:abstractNumId w:val="8"/></w:num>
</w:numbering>`
  );
  return await zip.generateAsync({ type: "nodebuffer" });
}
