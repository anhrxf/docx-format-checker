import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import fs from "node:fs";
import Module, { createRequire } from "node:module";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { NodeDOMParser, NodeXMLSerializer } from "./node-dom.mjs";
import {
  createSyntheticCustomNumberedHeadingDocx,
  createSyntheticMeidaDocx,
  createSyntheticPaperDocx,
} from "./synthetic-fixtures.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = path.resolve(__dirname, "..");
const REPO_ROOT = path.resolve(PROJECT_ROOT, "..");
const require = createRequire(import.meta.url);
const ts = require(path.join(PROJECT_ROOT, "node_modules/typescript"));
const JSZip = require(path.join(PROJECT_ROOT, "node_modules/jszip"));

globalThis.DOMParser = NodeDOMParser;
globalThis.XMLSerializer = NodeXMLSerializer;

// Runtime loader for TypeScript modules under src/ with @/* path resolution
const tsCache = new Map();
const origResolve = Module._resolveFilename;
Module._resolveFilename = function patchedResolve(request, parent, isMain, options) {
  if (request.startsWith("@/")) {
    const mapped = path.join(PROJECT_ROOT, "src", request.slice(2));
    return origResolve.call(this, mapped, parent, isMain, options);
  }
  return origResolve.call(this, request, parent, isMain, options);
};

require.extensions[".ts"] = function loadTs(mod, filename) {
  if (tsCache.has(filename)) {
    mod.exports = tsCache.get(filename);
    return;
  }
  const source = fs.readFileSync(filename, "utf8");
  const transpiled = ts.transpileModule(source, {
    compilerOptions: {
      module: ts.ModuleKind.CommonJS,
      target: ts.ScriptTarget.ES2020,
      esModuleInterop: true,
    },
    fileName: filename,
  });
  mod._compile(transpiled.outputText, filename);
  tsCache.set(filename, mod.exports);
};

require.extensions[".tsx"] = function loadTsx(mod, filename) {
  if (tsCache.has(filename)) {
    mod.exports = tsCache.get(filename);
    return;
  }
  const source = fs.readFileSync(filename, "utf8");
  const transpiled = ts.transpileModule(source, {
    compilerOptions: {
      module: ts.ModuleKind.CommonJS,
      target: ts.ScriptTarget.ES2020,
      jsx: ts.JsxEmit.ReactJSX,
      esModuleInterop: true,
    },
    fileName: filename,
  });
  mod._compile(transpiled.outputText, filename);
  tsCache.set(filename, mod.exports);
};

const { FORMAT_PRESETS } = require(path.join(PROJECT_ROOT, "src/lib/presets.ts"));
const { auditDocx, autoFixDocx, classifyDocxBlocksForAnalysis, cleanCopyPasteArtifacts, verifyAndConstrainAiBlueprint, verifyAndHealDocxXml } = require(path.join(PROJECT_ROOT, "src/lib/docxEngine.ts"));
const { extractRuleFromTemplate } = require(path.join(PROJECT_ROOT, "src/lib/templateExtractor.ts"));
const { classifyDocumentBlocks, parseNumberingMap } = require(path.join(PROJECT_ROOT, "src/lib/docxClassifier.ts"));
const { findForeignSpans, isIndonesianText, isValidAiItalicCandidate } = require(path.join(PROJECT_ROOT, "src/lib/foreignDetector.ts"));
const {
  analyzeDocumentWithAi,
  buildPass2BatchesWithContext,
  MAX_PASS2_CONTEXT_WINDOW,
  MAX_PASS2_CONTEXT_CHARS,
  MAX_VERIFY_FIX_PARAGRAPHS,
  runVerifyFixMicroPass,
} = require(path.join(PROJECT_ROOT, "src/lib/aiAnalyzerClient.ts"));
const {
  buildAiStatusPillSummary,
  dedupeEditorialWarnings,
  hasHighConfidenceTypoEvidence,
  isSafeTextPatch,
  markModelCooldown,
  modelCooldownUntil,
  orderModelsWithCooldown,
  pruneExpiredModelCooldowns,
  recordRateLimitAttempt,
  sanitizeContextParagraphs,
  sanitizeRawAiDocumentMap,
  sanitizeRawAiResponse,
} = require(path.join(PROJECT_ROOT, "src/lib/aiAnalyzerTypes.ts"));
const { POST: aiAnalyzePost, maxDuration } = require(path.join(PROJECT_ROOT, "src/app/api/ai-analyze/route.ts"));
const { POST: aiAssistantPost } = require(path.join(PROJECT_ROOT, "src/app/api/ai-assistant/route.ts"));
const {
  convertStaticListsToWordFields,
  detectStaticWordLists,
  inspectEditableParagraphs,
  inspectScannableDocxBlocks,
  applySurgicalEdit,
  renumberCaptions,
  sortBibliographyAlphabetically,
} = require(path.join(PROJECT_ROOT, "src/lib/docxSurgicalEditor.ts"));
const {
  buildOverlappingProseWindows,
  computeTurnitinSimilarityReport,
  extractAllScannableParagraphs,
  extractBodyParagraphsForAnalysis,
  runLocalAiStylometry,
  runLocalSimilarityCheck,
  runTurnitinStylometryWindows,
  selectRelevantDocumentContext,
  selectRepresentativeParagraphBatch,
  verifyParaphraseQuality,
} = require(path.join(PROJECT_ROOT, "src/lib/writingAnalysis.ts"));
const { stripMarkdownForPlainCopy } = require(path.join(PROJECT_ROOT, "src/components/ChatMarkdown.tsx"));
const { auditCaptions, detectTemplatePlaceholders, auditCitationsAndBibliography } = require(path.join(PROJECT_ROOT, "src/lib/docxQualityChecks.ts"));
const {
  buildPresetShareUrl,
  decodePresetFromShareToken,
  encodePresetToShareToken,
  exportPresetsToJson,
  parseImportedPresetsJson,
  sanitizeImportedFormatRule,
} = require(path.join(PROJECT_ROOT, "src/lib/presetSharing.ts"));
const { generateSampleMessyReportFile } = require(path.join(PROJECT_ROOT, "src/lib/sampleDocxGenerator.ts"));
const {
  extractDocxPaginationPlan,
  computePageNumberPlacements,
  formatDocxPageNumber,
  isDomElementTocLike,
  isFrontMatterSectionIndex,
  isMonospaceFontFamily,
  mapDocxFontToJsPdf,
  mapRenderedSectionsToOoxmlIndex,
  planPaginatedBlockGroups,
  renderedSectionHasBodyChapterOne,
  resolveSectionPageGeometry,
  shouldForcePageBreakBeforeHeading,
} = require(path.join(PROJECT_ROOT, "src/lib/docxPagination.ts"));
const { applyResolvedPageNumbersToDom, applyResolvedTocTabStops, extractFlattenedArticleBlocks, extractPreviewListFormattingData } = require(path.join(PROJECT_ROOT, "src/lib/pdfExporter.ts"));
const { PPR_SEQUENCE } = require(path.join(PROJECT_ROOT, "src/lib/ooxml.ts"));
const { parseBulletNumKeys, parseStylesContext } = require(path.join(PROJECT_ROOT, "src/lib/ooxml.ts"));
const { isSignatureOrApprovalTable } = require(path.join(PROJECT_ROOT, "src/lib/docx/sharedHelpers.ts"));

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const parser = new NodeDOMParser();

function attrW(el, name) {
  if (!el) return null;
  return el.getAttributeNS(W_NS, name) ?? el.getAttribute(`w:${name}`);
}

function directChild(parent, localName) {
  if (!parent) return null;
  for (const c of parent.childNodes) {
    if (c.nodeType === 1 && c.localName === localName) return c;
  }
  return null;
}

function directChildren(parent, localName) {
  const out = [];
  for (const c of parent.childNodes) {
    if (c.nodeType === 1 && c.localName === localName) out.push(c);
  }
  return out;
}

function getParaText(p) {
  const tsNodes = p.getElementsByTagNameNS(W_NS, "t");
  let s = "";
  for (const t of tsNodes) s += t.textContent ?? "";
  return s;
}

function isParaBold(p, stylesDoc) {
  const runs = directChildren(p, "r");
  const visible = runs.filter((r) => getParaTextLikeRun(r).trim().length > 0);
  if (visible.length > 0) {
    return visible.every((r) => {
      const rPr = directChild(r, "rPr");
      const b = rPr ? directChild(rPr, "b") : null;
      if (!b) return false;
      const v = attrW(b, "val");
      return v !== "0" && v !== "false";
    });
  }
  const pPr = directChild(p, "pPr");
  const stVal = attrW(pPr ? directChild(pPr, "pStyle") : null, "val");
  if (!stVal || !stylesDoc) return false;
  for (const st of stylesDoc.getElementsByTagNameNS(W_NS, "style")) {
    if (attrW(st, "styleId") === stVal) {
      const rPr = directChild(st, "rPr");
      const b = rPr ? directChild(rPr, "b") : null;
      return Boolean(b && attrW(b, "val") !== "0");
    }
  }
  return false;
}

function getParaTextLikeRun(r) {
  const tsNodes = r.getElementsByTagNameNS(W_NS, "t");
  let s = "";
  for (const t of tsNodes) s += t.textContent ?? "";
  return s;
}

async function runFixAndAudit(buf, name, rule) {
  const inFile = new File([buf], name, {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const fixedBlob = await autoFixDocx(inFile, rule);
  const outBuf = Buffer.from(await fixedBlob.arrayBuffer());
  const fixedFile = new File([outBuf], name.replace(/\.docx$/i, "_rapi.docx"), {
    type: fixedBlob.type,
  });
  const auditAfter = await auditDocx(fixedFile, rule);
  const zip = await JSZip.loadAsync(outBuf);
  const doc = parser.parseFromString(await zip.file("word/document.xml").async("text"), "application/xml");
  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  return { outBuf, auditAfter, zip, doc, stylesDoc };
}

function assertNoEmptyPageBreakBefore(bodyChildren, h1TextFragment) {
  for (let i = 1; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];
    if (el.localName !== "p") continue;
    const txt = getParaText(el).trim();
    if (!txt.includes(h1TextFragment)) continue;
    const prev = bodyChildren[i - 1];
    if (prev.localName === "p" && getParaText(prev).trim() === "") {
      const hasBr = prev.getElementsByTagNameNS(W_NS, "br").length > 0;
      const pPr = directChild(prev, "pPr");
      const hasSect = Boolean(pPr && directChild(pPr, "sectPr"));
      if (hasBr && !hasSect) {
        assert.fail(`Stray empty <w:br w:type="page"/> paragraph left before "${h1TextFragment}"`);
      }
    }
  }
}

function createKpTypographyDocx(font, { target = false } = {}) {
  const runStyle = (size, color = null, bold = false) =>
    `<w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:cs="${font}"/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/>${color ? `<w:color w:val="${color}"/>` : ""}${bold ? "<w:b/>" : ""}</w:rPr>`;
  const paragraph = (text, { style = "", size = 24, firstLine = null, line = 360, bold = false, color = null } = {}) =>
    `<w:p><w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ""}${firstLine !== null ? `<w:ind w:firstLine="${firstLine}"/>` : ""}${line !== null ? `<w:spacing w:line="${line}" w:lineRule="auto"/>` : ""}</w:pPr><w:r>${runStyle(size, color, bold)}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
  const longText = (subject) =>
    `Paragraf ${subject} menjelaskan pelaksanaan kegiatan dan hasil pengamatan secara terperinci untuk mendukung laporan kerja praktik mahasiswa.`;
  const tableParagraph = (text, size) =>
    `<w:p><w:r>${runStyle(size)}<w:t>${text}</w:t></w:r></w:p>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${tableParagraph("Komponen", target ? 19 : 22)}</w:tc><w:tc>${tableParagraph("Keterangan", target ? 19 : 22)}</w:tc></w:tr><w:tr><w:tc>${tableParagraph("Data 1", target ? 19 : 22)}</w:tc><w:tc>${tableParagraph("Data 2", target ? 19 : 22)}</w:tc></w:tr></w:tbl>`;
  const body = [
    paragraph("DAFTAR TABEL", { style: "Heading1", size: target ? 28 : 24, color: target ? "365F91" : null, bold: true }),
    `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:r>${runStyle(target ? 19 : 24)}<w:t>Tabel 1.1 Ringkasan Data</w:t><w:tab/><w:t>1</w:t><w:br/><w:t>Tabel 1.2 Hasil Pengamatan</w:t><w:tab/><w:t>2</w:t></w:r></w:p>`,
    paragraph("BAB I", { style: "Heading1", size: target ? 28 : 24, color: target ? "365F91" : null, bold: true }),
    paragraph(longText("bagian satu"), { size: target ? 19 : 24, jc: "both" }),
    paragraph("Gambar 1.1 Ringkasan et al. dari pengamatan", { style: "Caption", size: target ? 18 : 22, color: target ? "4F81BD" : null }),
    paragraph("BAB II", { style: "Heading1", size: target ? 28 : 24, color: target ? "365F91" : null, bold: true }),
    paragraph(longText("bagian dua"), { size: target ? 19 : 24, jc: "both" }),
    paragraph("BAB III", { style: "Heading1", size: target ? 28 : 24, color: target ? "365F91" : null, bold: true }),
    paragraph(longText("paragraf pertama"), { size: target ? 19 : 24, jc: "both" }),
    paragraph(longText("paragraf lanjutan"), { size: target ? 19 : 24, firstLine: 850, jc: "both" }),
    table,
  ].join("");
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`);
  zip.file(
    "word/document.xml",
    `<w:document xmlns:w="${W_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/><w:cols w:space="720"/></w:sectPr></w:body></w:document>`
  );
  const defaultFonts = target
    ? `<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" w:csTheme="minorBidi" w:eastAsiaTheme="minorEastAsia"/>`
    : `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/>`;
  const headingStyles = ["Heading1", "Heading2", "Heading3", "Heading4"]
    .map((id, index) => {
      const color = target ? `<w:color w:val="${index === 0 ? "365F91" : "4F81BD"}"/>` : "";
      const size = target ? (id === "Heading1" ? 28 : 26) : 24;
      const pPr =
        id === "Heading1"
          ? `<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720" w:hanging="360"/><w:spacing w:before="240" w:after="120"/></w:pPr>`
          : `<w:pPr><w:ind w:left="480" w:hanging="240"/><w:spacing w:before="120" w:after="80"/></w:pPr>`;
      return `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${pPr}<w:rPr><w:rFonts/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/>${color}</w:rPr></w:style>`;
    })
    .join("");
  const styles = `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr>${defaultFonts}<w:sz w:val="${target ? 22 : 24}"/><w:szCs w:val="${target ? 22 : 24}"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts/></w:rPr><w:pPr><w:ind w:firstLine="850"/><w:spacing w:line="360" w:lineRule="auto"/></w:pPr></w:style>${headingStyles}<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:rFonts/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="Caption"/><w:rPr><w:rFonts/><w:sz w:val="${target ? 18 : 22}"/><w:color w:val="${target ? "4F81BD" : "000000"}"/></w:rPr></w:style></w:styles>`;
  zip.file("word/styles.xml", styles);
  return zip.generateAsync({ type: "nodebuffer" });
}

async function verifyReportAssertions(buf, label) {
  const rule = FORMAT_PRESETS.find((p) => p.id === "skripsi-4433");
  assert.ok(rule, "Preset skripsi-4433 must exist");

  const { outBuf, auditAfter, zip, doc, stylesDoc } = await runFixAndAudit(buf, `${label}.docx`, rule);
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  const children = body.childNodes.filter((n) => n.nodeType === 1);

  const byText = (needle) =>
    children.find(
      (el) => el.localName === "p" && getParaText(el).trim().toUpperCase() === needle
    ) ??
    children.find(
      (el) =>
        el.localName === "p" &&
        getParaText(el).trim().toUpperCase().startsWith(needle)
    );

  // 1. All Chapters & Top-level sections must be Heading1, center, firstLine=0 (split BAB X + title merged cleanly with <w:br/>)
  const expectedH1 = [
    "LEMBAR PENGESAHAN",
    "KATA PENGANTAR",
    "DAFTAR ISI",
    ["BAB I", "PENDAHULUAN"],
    ["BAB II", "PROFIL PERUSAHAAN"],
    ["BAB III", "AKTIVITAS MAGANG"],
    ["BAB IV", "PERMASALAHAN DAN PEMBAHASAN SOLUSI"],
    ["BAB V", "KESIMPULAN DAN REKOMENDASI"],
    ["BAB VI", "REFLEKSI DIRI"],
    "DOKUMENTASI",
    "LAMPIRAN",
    "DAFTAR PUSTAKA",
  ];

  for (const h of expectedH1) {
    let p;
    let hLabel;
    if (Array.isArray(h)) {
      const [babPart, titlePart] = h;
      hLabel = `${babPart} ${titlePart}`;
      p = children.find((el) => {
        if (el.localName !== "p") return false;
        const up = getParaText(el).trim().toUpperCase();
        return up.startsWith(babPart) && up.includes(titlePart);
      });
      assert.ok(p, `[${label}] Missing merged H1: ${hLabel}`);
      assert.ok(p.getElementsByTagNameNS(W_NS, "br").length >= 1, `[${label}] Merged H1 '${hLabel}' must separate lines via <w:br/>`);
    } else {
      hLabel = h;
      p = byText(h);
      assert.ok(p, `[${label}] Missing H1: ${hLabel}`);
    }
    const pPr = directChild(p, "pPr");
    const pStyle = attrW(directChild(pPr, "pStyle"), "val");
    const jc = attrW(directChild(pPr, "jc"), "val");
    const ind = directChild(pPr, "ind");
    const fl = Number(attrW(ind, "firstLine") ?? 0);
    assert.equal(pStyle, "Heading1", `[${label}] ${hLabel} pStyle should be Heading1, got ${pStyle}`);
    assert.equal(jc, "center", `[${label}] ${hLabel} jc should be center, got ${jc}`);
    assert.equal(fl, 0, `[${label}] ${hLabel} firstLine must be 0, got ${fl}`);
  }

  // No stray blank pageBreak paragraphs before BAB II..VI / DOKUMENTASI / LAMPIRAN
  for (const bab of ["BAB II", "BAB III", "BAB IV", "BAB V", "BAB VI", "DOKUMENTASI", "LAMPIRAN"]) {
    assertNoEmptyPageBreakBefore(children, bab);
  }

  // 2. Hierarchical subheadings (H2 & H3) across Chapters I-VI must stay Heading2/Heading3, left, firstLine=0
  const expectedSubheadings = [
    ["1.1 Latar Belakang", "Heading2"],
    ["1.2.1 Tujuan Umum", "Heading3"],
    ["1.4 Sistematika Penulisan Laporan", "Heading2"],
    ["2.1 Deskripsi Perusahaan", "Heading2"],
    ["2.1.1 Sejarah Berdirinya", "Heading3"],
    ["2.2.1 Visi", "Heading3"],
    ["2.4 Strategi Bisnis", "Heading2"],
    ["3.1 Deskripsi Kegiatan Magang", "Heading2"],
    ["4.2 Saat Melakukan Pemasaran", "Heading2"],
    ["5.1 Kesimpulan", "Heading2"],
    ["5.2.1 Rekomendasi", "Heading3"],
    ["6.3 Memiliki Pengalaman", "Heading2"],
  ];

  for (const [sub, expectedStyle] of expectedSubheadings) {
    const p = byText(sub.toUpperCase());
    assert.ok(p, `[${label}] Missing subheading: ${sub}`);
    const pPr = directChild(p, "pPr");
    const pStyle = attrW(directChild(pPr, "pStyle"), "val");
    const jc = attrW(directChild(pPr, "jc"), "val");
    const ind = directChild(pPr, "ind");
    const fl = Number(attrW(ind, "firstLine") ?? 0);
    assert.equal(pStyle, expectedStyle, `[${label}] ${sub} pStyle got ${pStyle}`);
    assert.equal(jc, "left", `[${label}] ${sub} jc got ${jc}`);
    assert.equal(fl, 0, `[${label}] ${sub} firstLine must be 0, got ${fl}`);
  }

  // 3. Cover vertical spacing & Author/NIM bold preservation (never crushed to 40/100 2pt/5pt)
  const coverSub = byText("DI PERUSAHAAN CV. UTAMA JAYA PERKASA");
  const coverDisusun = byText("DISUSUN OLEH :");
  const coverAuthor = children.find((el) => el.localName === "p" && getParaText(el).trim() === "Meida Santika Putriasmi");
  const coverNim = byText("2116 29313");
  assert.ok(coverSub && coverDisusun && coverAuthor && coverNim, `[${label}] Cover elements missing`);
  const subSp = directChild(directChild(coverSub, "pPr"), "spacing");
  const disusunSp = directChild(directChild(coverDisusun, "pPr"), "spacing");
  const nimSp = directChild(directChild(coverNim, "pPr"), "spacing");
  assert.equal(attrW(subSp, "after"), "720", `[${label}] Cover subtitle after spacing altered: ${attrW(subSp, "after")}`);
  assert.equal(attrW(disusunSp, "before"), "240", `[${label}] Cover Disusun before spacing altered`);
  assert.equal(attrW(disusunSp, "after"), "240", `[${label}] Cover Disusun after spacing altered`);
  assert.equal(attrW(nimSp, "after"), "960", `[${label}] Cover NIM after spacing altered: ${attrW(nimSp, "after")}`);
  assert.equal(isParaBold(coverAuthor, stylesDoc), true, `[${label}] Cover Author lost bold`);
  assert.equal(isParaBold(coverNim, stylesDoc), true, `[${label}] Cover NIM lost bold`);

  // 4. TOC Table Hierarchy preserved via w:ind w:left
  const tocTbl = children.find((el) => {
    if (el.localName !== "tbl") return false;
    return directChildren(el, "tr").length >= 15;
  });
  assert.ok(tocTbl, `[${label}] TOC table missing`);
  const findTocRowLeft = (needle) => {
    for (const tr of directChildren(tocTbl, "tr")) {
      const tc0 = directChildren(tr, "tc")[0];
      if (!tc0) continue;
      const p0 = directChild(tc0, "p");
      if (p0 && getParaText(p0).includes(needle)) {
        const pPr = directChild(p0, "pPr");
        const ind = pPr ? directChild(pPr, "ind") : null;
        return {
          left: Number(attrW(ind, "left") ?? 0),
          firstLine: Number(attrW(ind, "firstLine") ?? 0),
          line: Number(attrW(pPr ? directChild(pPr, "spacing") : null, "line") ?? 0),
        };
      }
    }
    return null;
  };
  const tocBab1 = findTocRowLeft("BAB I");
  const toc11 = findTocRowLeft("1.1 Latar Belakang");
  const toc121 = findTocRowLeft("1.2.1 Tujuan Umum");
  assert.ok(tocBab1 && toc11 && toc121, `[${label}] TOC rows missing`);
  assert.equal(tocBab1.left, 0, `[${label}] TOC BAB I should have left=0`);
  assert.ok(toc11.left >= 280, `[${label}] TOC 1.1 should be indented, got ${toc11.left}`);
  assert.ok(toc121.left > toc11.left, `[${label}] TOC 1.2.1 (${toc121.left}) should indent deeper than 1.1 (${toc11.left})`);
  assert.equal(toc11.firstLine, 0, `[${label}] TOC row must have firstLine=0`);
  assert.equal(toc11.line, 240, `[${label}] Table row spacing must be 1.0x (240)`);

  // 5. Scan attachment caption + parenthesized caption must not be body/both/firstLine=567
  const hadir1 = byText("DAFTAR HADIR DAN KEGIATAN MAGANG (HALAMAN 1)");
  assert.ok(hadir1, `[${label}] Missing scan caption Daftar Hadir Halaman 1`);
  const h1pPr = directChild(hadir1, "pPr");
  assert.equal(Number(attrW(directChild(h1pPr, "ind"), "firstLine") ?? 0), 0, `[${label}] Scan caption got firstLine indent`);
  assert.equal(attrW(directChild(h1pPr, "jc"), "val"), "center", `[${label}] Scan caption not centered`);

  const allDocTextParas = doc.getElementsByTagNameNS(W_NS, "p");
  for (const p of allDocTextParas) {
    if (getParaText(p).includes("(Dokumentasi proyek")) {
      const pPr = directChild(p, "pPr");
      assert.equal(Number(attrW(directChild(pPr, "ind"), "firstLine") ?? 0), 0, `[${label}] Parenthesized caption got firstLine indent`);
    }
  }

  // 5b. Multi-line ALL-CAPS institution header in LAMPIRAN must NEVER flip from CENTER to RIGHT
  const lampiranInst = children.find(
    (el) => el.localName === "p" && getParaText(el).includes("YAYASAN KELUARGA PAHLAWAN")
  );
  assert.ok(lampiranInst, `[${label}] Missing Lampiran ALL-CAPS institution header`);
  const lInstPr = directChild(lampiranInst, "pPr");
  assert.equal(attrW(directChild(lInstPr, "jc"), "val"), "center", `[${label}] Lampiran ALL-CAPS institution header flipped from center`);
  assert.equal(Number(attrW(directChild(lInstPr, "ind"), "firstLine") ?? 0), 0, `[${label}] Lampiran header got firstLine`);
  assert.equal(directChild(lInstPr, "pageBreakBefore"), null, `[${label}] Lampiran header wrongly got pageBreakBefore`);

  // 6. Kampus Multi-section & PAGE fields: Cover (titlePg, no footer) -> Front (lowerRoman start=2) -> Body (decimal start=1)
  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  assert.ok(sectPrs.length >= 3, `[${label}] Expected >=3 sections (Cover, Front, Body), got ${sectPrs.length}`);
  const relsXml = parser.parseFromString(await zip.file("word/_rels/document.xml.rels").async("text"), "application/xml");
  const relTargets = new Map();
  for (const r of relsXml.getElementsByTagName("Relationship")) {
    relTargets.set(r.getAttribute("Id"), r.getAttribute("Target"));
  }

  // Cover section 0: titlePg and no footerReference
  assert.ok(directChild(sectPrs[0], "titlePg"), `[${label}] Cover section must have <w:titlePg/>`);
  assert.equal(directChildren(sectPrs[0], "footerReference").length, 0, `[${label}] Cover section must have no footerReference`);

  // Front section 1: lowerRoman starting at ii (start="2") + footer PAGE field
  const frontPnt = directChild(sectPrs[1], "pgNumType");
  assert.equal(attrW(frontPnt, "fmt"), "lowerRoman", `[${label}] Front section must use lowerRoman`);
  assert.equal(attrW(frontPnt, "start"), "2", `[${label}] Front section must start Roman at ii (start="2") after Cover`);
  const frontFtr = directChild(sectPrs[1], "footerReference");
  assert.ok(frontFtr, `[${label}] Front section must reference footer`);
  const frontRid = frontFtr.getAttributeNS(R_NS, "id") ?? frontFtr.getAttribute("r:id");
  const frontPartXml = await zip.file(`word/${relTargets.get(frontRid)}`).async("text");
  assert.ok(/\bPAGE\b/.test(frontPartXml), `[${label}] Front footer missing PAGE field`);

  // Body section 2+: decimal start=1 + footer PAGE field
  const bodyPnt = directChild(sectPrs[2], "pgNumType");
  assert.equal(attrW(bodyPnt, "fmt"), "decimal", `[${label}] Body section must use decimal`);
  assert.equal(attrW(bodyPnt, "start"), "1", `[${label}] Body section must restart at 1`);
  const bodyFtr = directChild(sectPrs[2], "footerReference");
  assert.ok(bodyFtr, `[${label}] Body section must reference footer`);

  // 7. Bibliography hanging indent
  const bibP = byText("AHMAD IQBAL FAUZI");
  assert.ok(bibP, `[${label}] Missing bibliography paragraph`);
  const bibInd = directChild(directChild(bibP, "pPr"), "ind");
  assert.equal(attrW(bibInd, "left"), "720", `[${label}] Bibliography left indent should be 720`);
  assert.equal(attrW(bibInd, "hanging"), "720", `[${label}] Bibliography hanging indent should be 720`);
  assert.equal(attrW(bibInd, "firstLine"), null, `[${label}] Bibliography must not have firstLine`);

  // 8. Post-fix Audit score & stats
  assert.ok(auditAfter.score >= 95, `[${label}] Expected post-fix audit score >= 95, got ${auditAfter.score}: ${JSON.stringify(auditAfter.issues)}`);
  assert.equal(auditAfter.stats.hasCoverPage, true, `[${label}] audit stats hasCoverPage should be true`);
  assert.equal(auditAfter.stats.hasTableOfContents, true, `[${label}] audit stats hasTableOfContents should be true`);
  assert.equal(auditAfter.stats.hasPageNumbers, true, `[${label}] audit stats hasPageNumbers should be true`);
  assert.ok(auditAfter.stats.headingCounts.h1 >= 12, `[${label}] Expected H1 >= 12 (with merged BAB+Title), got ${auditAfter.stats.headingCounts.h1}`);
  assert.ok(auditAfter.stats.headingCounts.h2 >= 8, `[${label}] Expected H2 >= 8, got ${auditAfter.stats.headingCounts.h2}`);
  assert.ok(auditAfter.stats.headingCounts.h3 >= 4, `[${label}] Expected H3 >= 4, got ${auditAfter.stats.headingCounts.h3}`);

  return outBuf;
}

async function verifyAll14Presets(paperBuf, meidaBuf) {
  assert.equal(FORMAT_PRESETS.length, 14, "Must have exactly 14 presets");
  const tek = FORMAT_PRESETS.find((p) => p.id === "laporan-teknis-arial");
  assert.equal(tek.badge, "Umum", "Laporan Teknis badge must be Umum");

  const samplesOut = new Map();
  for (const preset of FORMAT_PRESETS) {
    const srcBuf = preset.hasCoverPage ? meidaBuf : paperBuf;
    const { outBuf, auditAfter, zip, doc } = await runFixAndAudit(srcBuf, `${preset.id}.docx`, preset);
    const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
    const lastSect = sectPrs[sectPrs.length - 1];
    const pgSz = directChild(lastSect, "pgSz");
    const pgMar = directChild(lastSect, "pgMar");
    const cols = directChild(lastSect, "cols");

    const expW = preset.paper === "A4" ? 11906 : 12240;
    const expH = preset.paper === "A4" ? 16838 : 15840;
    assert.ok(Math.abs(Number(attrW(pgSz, "w")) - expW) <= 5, `${preset.id} paper width mismatch`);
    assert.ok(Math.abs(Number(attrW(pgSz, "h")) - expH) <= 5, `${preset.id} paper height mismatch`);

    const checkMar = (attr, cm) =>
      assert.ok(
        Math.abs(Number(attrW(pgMar, attr)) - Math.round(cm * 566.9291338583)) <= 20,
        `${preset.id} margin ${attr} mismatch`
      );
    checkMar("top", preset.marginsCm.top);
    checkMar("bottom", preset.marginsCm.bottom);
    checkMar("left", preset.marginsCm.left);
    checkMar("right", preset.marginsCm.right);
    for (let sIdx = 0; sIdx < sectPrs.length; sIdx++) {
      const sMar = directChild(sectPrs[sIdx], "pgMar");
      assert.ok(attrW(sMar, "header") && attrW(sMar, "footer") && attrW(sMar, "gutter") !== null, `${preset.id} sect ${sIdx} pgMar missing header/footer/gutter`);
    }

    assert.equal(Number(attrW(cols, "num") ?? 1), preset.columns, `${preset.id} columns mismatch`);

    // 2-column Continuous Section Break check (continuous break lives on Section 1 per OOXML)
    if (preset.columns === 2) {
      assert.ok(sectPrs.length >= 2, `${preset.id} must keep 1-col header + continuous break before 2-col body`);
      const type0 = directChild(sectPrs[0], "type");
      const cols0 = directChild(sectPrs[0], "cols");
      const type1 = directChild(sectPrs[1], "type");
      const cols1 = directChild(sectPrs[1], "cols");
      assert.equal(type0, null, `${preset.id} section 0 must not carry continuous break`);
      assert.equal(Number(attrW(cols0, "num") ?? 1), 1, `${preset.id} section 0 must stay 1 column`);
      assert.equal(attrW(type1, "val"), "continuous", `${preset.id} section 1 must have continuous break`);
      assert.equal(Number(attrW(cols1, "num") ?? 1), 2, `${preset.id} section 1 must switch to 2 columns`);
    }

    // International top-right PAGE check
    if (["apa-standar", "mla-standar", "chicago-turabian"].includes(preset.id)) {
      const hasHeaderRef = directChild(lastSect, "headerReference") !== null;
      assert.ok(hasHeaderRef, `${preset.id} must attach headerReference for top-right page numbering`);
      const hdrFiles = Object.keys(zip.files).filter((n) => /^word\/header\d*\.xml$/i.test(n));
      assert.ok(hdrFiles.length >= 1, `${preset.id} must create header XML`);
      const hdrText = await zip.file(hdrFiles[0]).async("text");
      assert.ok(/\bPAGE\b/.test(hdrText) && hdrText.includes('val="right"'), `${preset.id} header must right-align PAGE`);
    }

    // Body justification, spacing, and after=0 check on representative narrative body paragraph
    const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
    const narrative = directChildren(body, "p").find((p) => {
      const txt = getParaText(p);
      return (
        txt.includes("Subsequent body paragraphs") ||
        txt.includes("Perusahaan ini didirikan")
      );
    });
    assert.ok(narrative, `${preset.id} missing narrative body para`);
    const nPr = directChild(narrative, "pPr");
    assert.equal(
      attrW(directChild(nPr, "jc"), "val"),
      preset.justifyBody ? "both" : "left",
      `${preset.id} body alignment mismatch`
    );
    const nSp = directChild(nPr, "spacing");
    assert.equal(
      Number(attrW(nSp, "after")),
      Math.round(preset.spaceAfterPt * 20),
      `${preset.id} body spaceAfter mismatch`
    );
    assert.equal(
      Number(attrW(nSp, "line")),
      Math.round(preset.lineSpacing * 240),
      `${preset.id} body lineSpacing mismatch`
    );

    assert.ok(auditAfter.score >= 88, `${preset.id} audit score too low (${auditAfter.score}): ${JSON.stringify(auditAfter.issues)}`);
    samplesOut.set(preset.id, outBuf);
  }
  return samplesOut;
}

async function checkNoOrphanHeaderFooterParts(zip, doc, relsDoc, ctDoc, label) {
  const hfFileRe = /^word\/(header|footer)[^/]*\.xml$/i;
  const zipHfFiles = new Set(Object.keys(zip.files).filter((n) => hfFileRe.test(n)));

  const referencedRIds = new Set();
  for (const tag of ["headerReference", "footerReference"]) {
    for (const ref of doc.getElementsByTagNameNS(W_NS, tag)) {
      const rid = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id");
      if (rid) referencedRIds.add(rid);
    }
  }

  const relHfTargets = new Set();
  for (const rel of relsDoc.getElementsByTagName("Relationship")) {
    const type = rel.getAttribute("Type") ?? "";
    const target = rel.getAttribute("Target") ?? "";
    const normTarget = target.startsWith("word/")
      ? target
      : `word/${target.replace(/^\/+/, "")}`;
    if (
      /\/(header|footer)$/i.test(type) ||
      hfFileRe.test(normTarget)
    ) {
      const id = rel.getAttribute("Id") ?? "";
      assert.ok(
        referencedRIds.has(id),
        `${label} orphan header/footer relationship ${id} -> ${normTarget} not referenced by any sectPr`
      );
      assert.ok(
        zipHfFiles.has(normTarget),
        `${label} relationship ${id} -> ${normTarget} missing from ZIP`
      );
      relHfTargets.add(normTarget);
    }
  }

  for (const zFile of zipHfFiles) {
    assert.ok(
      relHfTargets.has(zFile),
      `${label} orphan header/footer file ${zFile} in ZIP without active document.xml.rels link`
    );
  }

  for (const ov of ctDoc.getElementsByTagName("Override")) {
    const partName = (ov.getAttribute("PartName") ?? "").replace(/^\/+/, "");
    if (hfFileRe.test(partName)) {
      assert.ok(
        zipHfFiles.has(partName),
        `${label} stale [Content_Types].xml Override ${partName} not present in ZIP`
      );
    }
  }
}

async function verifyIdempotencyAndZeroOrphans(inputBuf, rule, label) {
  const pass1Blob = await autoFixDocx(
    new File([inputBuf], `${label}_p1.docx`, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    rule
  );
  const pass1Buf = Buffer.from(await pass1Blob.arrayBuffer());
  const pass2Blob = await autoFixDocx(
    new File([pass1Buf], `${label}_p2.docx`, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    rule
  );
  const pass2Buf = Buffer.from(await pass2Blob.arrayBuffer());

  const inspectPass = async (buf, passName) => {
    const zip = await JSZip.loadAsync(buf);
    const doc = parser.parseFromString(await zip.file("word/document.xml").async("text"), "application/xml");
    const relsDoc = parser.parseFromString(await zip.file("word/_rels/document.xml.rels").async("text"), "application/xml");
    const ctDoc = parser.parseFromString(await zip.file("[Content_Types].xml").async("text"), "application/xml");
    await checkNoOrphanHeaderFooterParts(zip, doc, relsDoc, ctDoc, `${label}-${passName}`);
    const sectCount = doc.getElementsByTagNameNS(W_NS, "sectPr").length;
    const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
    const jcSeq = directChildren(body, "p").map((p) =>
      attrW(directChild(directChild(p, "pPr"), "jc"), "val") ?? ""
    );
    return { sectCount, jcSeq };
  };

  const s1 = await inspectPass(pass1Buf, "pass1");
  const s2 = await inspectPass(pass2Buf, "pass2");
  assert.equal(
    s2.sectCount,
    s1.sectCount,
    `${label} section count changed across 2x passes (${s1.sectCount} -> ${s2.sectCount})`
  );
  assert.deepEqual(
    s2.jcSeq,
    s1.jcSeq,
    `${label} paragraph alignments changed between autoFix pass 1 and pass 2`
  );
}

async function verifyApaGoldStandard(inputBuf, label, customRule = null) {
  const rule = customRule ?? FORMAT_PRESETS.find((r) => r.id === "apa-standar");
  assert.ok(rule, "apa-standar preset must exist");
  const expFont = rule.fontFamily;
  const expHalfPt = Math.round(rule.fontSizePt * 2);

  const fixedBlob = await autoFixDocx(
    new File([inputBuf], `${label}.docx`, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    rule
  );
  const outBuf = Buffer.from(await fixedBlob.arrayBuffer());
  const auditAfter = await auditDocx(
    new File([outBuf], `${label}_rapi.docx`, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    rule
  );
  assert.ok(
    auditAfter.score >= 88,
    `${label} APA audit score too low (${auditAfter.score}): ${JSON.stringify(auditAfter.issues)}`
  );

  const zip = await JSZip.loadAsync(outBuf);
  const doc = parser.parseFromString(await zip.file("word/document.xml").async("text"), "application/xml");
  const stylesDoc = parser.parseFromString(await zip.file("word/styles.xml").async("text"), "application/xml");
  const relsDoc = parser.parseFromString(await zip.file("word/_rels/document.xml.rels").async("text"), "application/xml");
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  const ps = directChildren(body, "p");
  const tbls = directChildren(body, "tbl");

  const findPara = (sub) => ps.find((p) => getParaText(p).includes(sub));
  const checkRunItalic = (r) => {
    const rPr = directChild(r, "rPr");
    const it = rPr ? directChild(rPr, "i") : null;
    if (!it) return false;
    const v = attrW(it, "val");
    return v !== "0" && v !== "false";
  };
  const checkRunBold = (r) => {
    const rPr = directChild(r, "rPr");
    const b = rPr ? directChild(rPr, "b") : null;
    if (!b) return false;
    const v = attrW(b, "val");
    return v !== "0" && v !== "false";
  };
  const checkFontSz = (r, expFont, expSz) => {
    const rPr = directChild(r, "rPr");
    const rf = rPr ? directChild(rPr, "rFonts") : null;
    const sz = rPr ? directChild(rPr, "sz") : null;
    assert.equal(attrW(rf, "ascii"), expFont, `${label} run ascii font mismatch`);
    if (expSz !== undefined) {
      assert.equal(attrW(sz, "val"), String(expSz), `${label} run sz mismatch`);
    }
  };

  // 1. Bug #3: Running Head + PAGE header preserved & normalized to TNR 12pt
  const relMap = new Map();
  for (const rel of relsDoc.getElementsByTagName("Relationship")) {
    relMap.set(rel.getAttribute("Id") ?? "", rel.getAttribute("Target") ?? "");
  }
  const lastSect = doc.getElementsByTagNameNS(W_NS, "sectPr")[0];
  const hdrRef = directChild(lastSect, "headerReference");
  assert.ok(hdrRef, `${label} missing headerReference`);
  const hdrRid = hdrRef.getAttributeNS(R_NS, "id") ?? hdrRef.getAttribute("r:id");
  const hdrTarget = relMap.get(hdrRid);
  assert.equal(hdrTarget, "header1.xml", `${label} must preserve original header1.xml Running Head`);
  const hdrXmlText = await zip.file(`word/${hdrTarget}`).async("text");
  assert.ok(
    hdrXmlText.includes("COMPARISON OF") && /\bPAGE\b/.test(hdrXmlText),
    `${label} header1.xml must retain Running Head text and PAGE field`
  );
  const hdrDoc = parser.parseFromString(hdrXmlText, "application/xml");
  for (const r of hdrDoc.getElementsByTagNameNS(W_NS, "r")) {
    checkFontSz(r, expFont, expHalfPt);
  }

  // 2. Bug #6: Title Page double spacing (480) + bold + superscript preserved
  const coverTitle = findPara("With Online and Paper-Based Administration");
  const coverAuthors = findPara("Claudia J. Stanny1 and James E. Arruda2");
  const coverAff1 = findPara("Center for University Teaching");
  assert.ok(coverTitle && coverAuthors && coverAff1, `${label} cover paragraphs missing`);
  for (const cp of [coverTitle, coverAuthors, coverAff1]) {
    const cpPr = directChild(cp, "pPr");
    const cSp = directChild(cpPr, "spacing");
    assert.equal(attrW(directChild(cpPr, "jc"), "val"), "center", `${label} cover must center`);
    assert.equal(Number(attrW(cSp, "line")), 480, `${label} cover must use 2.0x (480) line spacing`);
    assert.equal(Number(attrW(cSp, "before") ?? 0), 0, `${label} cover before must be 0`);
    assert.equal(Number(attrW(cSp, "after") ?? 0), 0, `${label} cover after must be 0`);
  }
  assert.ok(checkRunBold(directChildren(coverTitle, "r")[0]), `${label} cover title must be bold`);
  const supRuns = directChildren(coverAuthors, "r").filter((r) => {
    const rPr = directChild(r, "rPr");
    const va = rPr ? directChild(rPr, "vertAlign") : null;
    return attrW(va, "val") === "superscript";
  });
  assert.equal(supRuns.length, 2, `${label} author affiliation superscripts 1 & 2 must remain`);

  // 3. Bug #5: Abstract body & Keywords:
  const absBody = findPara("When institutions administer student evaluations");
  const kwPara = findPara("Keywords:");
  assert.ok(absBody && kwPara, `${label} Abstract body and Keywords missing`);
  const absPr = directChild(absBody, "pPr");
  assert.equal(attrW(directChild(absPr, "jc"), "val"), "left", `${label} abstract body must be LEFT`);
  assert.equal(Number(attrW(directChild(absPr, "ind"), "firstLine") ?? 0), 0, `${label} abstract body firstLine must be 0`);
  assert.equal(Number(attrW(directChild(absPr, "spacing"), "line")), 480, `${label} abstract body must be 2.0x`);
  const kwPr = directChild(kwPara, "pPr");
  assert.equal(attrW(directChild(kwPr, "jc"), "val"), "left", `${label} Keywords must be LEFT`);
  assert.equal(Number(attrW(directChild(kwPr, "ind"), "firstLine") ?? 0), 720, `${label} Keywords must indent 720 dxa`);
  assert.equal(Number(attrW(directChild(kwPr, "spacing"), "line")), 480, `${label} Keywords must be 2.0x`);
  assert.equal(kwPara.getElementsByTagNameNS(W_NS, "tab").length, 0, `${label} Keywords leading tab stripped cleanly`);
  for (const r of directChildren(kwPara, "r")) {
    const t = getParaText(r);
    if (!t) continue;
    checkFontSz(r, expFont, expHalfPt);
    if (/college teaching/i.test(t)) {
      assert.equal(checkRunItalic(r), false, `${label} Keywords terms must NOT be italic`);
    } else if (/Keywords|:/i.test(t)) {
      assert.equal(checkRunItalic(r), true, `${label} 'Keywords:' label must be italic`);
    }
  }

  // 4. Bug #4: Headings H1-H5 in styles.xml & Heading3 in document.xml
  const getStyle = (sid) => {
    for (const st of stylesDoc.getElementsByTagNameNS(W_NS, "style")) {
      if (attrW(st, "styleId") === sid) return st;
    }
    return null;
  };
  for (const [sid, expJc, expBold, expItalic, expFirstLine] of [
    ["Heading1", "center", true, false, 0],
    ["Heading2", "left", true, false, 0],
    ["Heading3", "left", true, true, 0],
    ["Heading4", "left", true, false, 720],
    ["Heading5", "left", true, true, 720],
  ]) {
    const st = getStyle(sid);
    assert.ok(st, `${label} styles.xml missing ${sid}`);
    const sPPr = directChild(st, "pPr");
    const sRPr = directChild(st, "rPr");
    assert.equal(attrW(directChild(sPPr, "jc"), "val"), expJc, `${label} ${sid} jc mismatch`);
    assert.equal(
      Number(attrW(directChild(sPPr, "ind"), "firstLine") ?? 0),
      expFirstLine,
      `${label} ${sid} firstLine mismatch`
    );
    const bEl = directChild(sRPr, "b");
    const iEl = directChild(sRPr, "i");
    const bOn = Boolean(bEl && attrW(bEl, "val") !== "0");
    const iOn = Boolean(iEl && attrW(iEl, "val") !== "0");
    assert.equal(bOn, expBold, `${label} ${sid} bold mismatch`);
    assert.equal(iOn, expItalic, `${label} ${sid} italic mismatch`);
    assert.equal(attrW(directChild(sRPr, "sz"), "val"), String(expHalfPt), `${label} ${sid} sz mismatch`);
  }
  const h3Para = findPara("Improving SET Response Rates");
  assert.ok(h3Para, `${label} Heading3 sample missing`);
  assert.equal(attrW(directChild(directChild(h3Para, "pPr"), "pStyle"), "val"), "Heading3");

  // 5. Bug #2: 24 References hyperlinks keep Hyperlink rStyle & blue style (never 000000)
  let hyperlinkCount = 0;
  for (const hl of doc.getElementsByTagNameNS(W_NS, "hyperlink")) {
    hyperlinkCount++;
    for (const r of directChildren(hl, "r")) {
      checkFontSz(r, expFont, expHalfPt);
      const rPr = directChild(r, "rPr");
      assert.equal(attrW(directChild(rPr, "rStyle"), "val"), "Hyperlink", `${label} hyperlink lost rStyle`);
      const colEl = directChild(rPr, "color");
      assert.notEqual(attrW(colEl, "val"), "000000", `${label} hyperlink color must NOT be forced to 000000`);
    }
  }
  assert.ok(hyperlinkCount >= 24, `${label} expected >= 24 DOI hyperlinks, found ${hyperlinkCount}`);
  const hlStyle = getStyle("Hyperlink");
  assert.equal(attrW(directChild(directChild(hlStyle, "rPr"), "color"), "val"), "0563C1");

  // 6. Bug #1: Table 1 horizontal-only tcBorders preserved & zero vertical lines
  assert.ok(tbls.length >= 1, `${label} Table 1 missing`);
  const tbl1 = tbls[0];
  const tblBorders = directChild(directChild(tbl1, "tblPr"), "tblBorders");
  for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    assert.equal(attrW(directChild(tblBorders, side), "val"), "none", `${label} tblBorders ${side} must be none`);
  }
  const tblRows = directChildren(tbl1, "tr");
  assert.equal(tblRows.length, 5, `${label} Table 1 row count changed`);
  let seenHorizSingle = 0;
  for (const tr of tblRows) {
    for (const tc of directChildren(tr, "tc")) {
      const tcPr = directChild(tc, "tcPr");
      const shd = directChild(tcPr, "shd");
      assert.notEqual(attrW(shd, "fill"), "EAEAEA", `${label} APA table must not have grey fill`);
      const tcb = directChild(tcPr, "tcBorders");
      if (!tcb) continue;
      for (const vSide of ["left", "right", "insideV"]) {
        const vb = directChild(tcb, vSide);
        assert.ok(!vb || attrW(vb, "val") === "none", `${label} APA table must not have vertical ${vSide} border`);
      }
      for (const hSide of ["top", "bottom"]) {
        const hb = directChild(tcb, hSide);
        if (hb && attrW(hb, "val") === "single") seenHorizSingle++;
      }
    }
  }
  assert.ok(seenHorizSingle >= 10, `${label} APA horizontal tcBorders wiped (${seenHorizSingle})`);

  // 7. Bug #7: Table 1, Table title, Figure 1, Figure title, left drawing, and Note.
  const tblNumP = ps.find((p) => getParaText(p).trim() === "Table 1");
  const tblTitleP = findPara("Means and Standard Deviations for Response Rates");
  const figNumP = ps.find((p) => getParaText(p).trim() === "Figure 1");
  const figTitleP = findPara("Scatterplot Depicting the Correlation");
  const drawP = ps.find((p) => p.getElementsByTagNameNS(W_NS, "drawing").length > 0);
  const noteTableP = findPara("Student evaluations of teaching (SETs) were administered");
  const noteFigP = findPara("Evaluation ratings were made during the 2014 fall");
  assert.ok(tblNumP && tblTitleP && figNumP && figTitleP && drawP && noteTableP && noteFigP);

  for (const numP of [tblNumP, figNumP]) {
    const np = directChild(numP, "pPr");
    assert.equal(attrW(directChild(np, "jc"), "val"), "left");
    assert.equal(Number(attrW(directChild(np, "ind"), "firstLine") ?? 0), 0);
    assert.equal(Number(attrW(directChild(np, "spacing"), "line")), 480);
    const r0 = directChildren(numP, "r")[0];
    assert.equal(checkRunBold(r0), true, `${label} Table/Figure label must be bold`);
    assert.equal(checkRunItalic(r0), false, `${label} Table/Figure label must not be italic`);
  }
  for (const titleP of [tblTitleP, figTitleP]) {
    const tp = directChild(titleP, "pPr");
    assert.equal(attrW(directChild(tp, "jc"), "val"), "left");
    assert.equal(Number(attrW(directChild(tp, "ind"), "firstLine") ?? 0), 0);
    assert.equal(Number(attrW(directChild(tp, "spacing"), "line")), 480);
    const r0 = directChildren(titleP, "r")[0];
    assert.equal(checkRunBold(r0), false, `${label} Table/Figure title must not be bold`);
    assert.equal(checkRunItalic(r0), true, `${label} Table/Figure title must be italic`);
  }
  const drawPr = directChild(drawP, "pPr");
  assert.equal(attrW(directChild(drawPr, "jc"), "val"), "left", `${label} APA Figure image must be LEFT aligned`);
  assert.equal(Number(attrW(directChild(drawPr, "ind"), "firstLine") ?? 0), 0);

  for (const npP of [noteTableP, noteFigP]) {
    const np = directChild(npP, "pPr");
    assert.equal(attrW(directChild(np, "jc"), "val"), "left");
    assert.equal(Number(attrW(directChild(np, "ind"), "firstLine") ?? 0), 0);
    assert.equal(Number(attrW(directChild(np, "spacing"), "line")), 480);
    for (const r of directChildren(npP, "r")) {
      const t = getParaText(r);
      if (!t.trim()) continue;
      if (/^Note\./i.test(t.trim())) {
        assert.equal(checkRunItalic(r), true, `${label} 'Note.' prefix must be italic`);
      } else {
        assert.equal(checkRunItalic(r), false, `${label} Note body must not be italic: ${t}`);
      }
    }
  }
  assert.ok(noteTableP.getElementsByTagNameNS(W_NS, "br").length >= 1, `${label} page break before Figure 1 must stay intact`);

  // 8. Bug #8: word/footnotes.xml font normalized + FootnoteReference superscript preserved
  const fnXml = await zip.file("word/footnotes.xml")?.async("text");
  assert.ok(fnXml, `${label} missing word/footnotes.xml`);
  const fnDoc = parser.parseFromString(fnXml, "application/xml");
  let verifiedFootnotes = 0;
  for (const fn of fnDoc.getElementsByTagNameNS(W_NS, "footnote")) {
    const id = Number(attrW(fn, "id") ?? "");
    if (!Number.isFinite(id) || id <= 0) continue;
    verifiedFootnotes++;
    let sawRef = false;
    for (const r of fn.getElementsByTagNameNS(W_NS, "r")) {
      const rPr = directChild(r, "rPr");
      const rf = rPr ? directChild(rPr, "rFonts") : null;
      assert.equal(attrW(rf, "ascii"), expFont, `${label} footnote ${id} font must be ${expFont}`);
      if (rPr && attrW(directChild(rPr, "rStyle"), "val") === "FootnoteReference") {
        sawRef = true;
      }
    }
    assert.ok(sawRef, `${label} footnote ${id} missing FootnoteReference rStyle`);
  }
  assert.ok(verifiedFootnotes >= 2, `${label} expected >= 2 footnotes`);
  const fnCharStyle = getStyle("FootnoteTextChar");
  assert.equal(
    attrW(directChild(directChild(fnCharStyle, "rPr"), "rFonts"), "ascii"),
    expFont,
    `${label} FootnoteTextChar must use ${expFont}`
  );

  // 9. Idempotency check on already-formatted APA output
  const secondBlob = await autoFixDocx(
    new File([outBuf], `${label}_pass2.docx`, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    rule
  );
  const secondBuf = Buffer.from(await secondBlob.arrayBuffer());
  const auditPass2 = await auditDocx(
    new File([secondBuf], `${label}_pass2_audit.docx`, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    rule
  );
  assert.equal(auditPass2.score, 100, `${label} pass-2 audit should be 100, got ${auditPass2.score}: ${JSON.stringify(auditPass2.issues)}`);
  const zip2 = await JSZip.loadAsync(secondBuf);
  const doc2 = parser.parseFromString(await zip2.file("word/document.xml").async("text"), "application/xml");
  const rels2 = parser.parseFromString(await zip2.file("word/_rels/document.xml.rels").async("text"), "application/xml");
  const ct2 = parser.parseFromString(await zip2.file("[Content_Types].xml").async("text"), "application/xml");
  await checkNoOrphanHeaderFooterParts(zip2, doc2, rels2, ct2, `${label}-pass2`);
  const h3Pass2 = directChildren(doc2.getElementsByTagNameNS(W_NS, "body")[0], "p").find((p) =>
    getParaText(p).includes("Improving SET Response Rates")
  );
  assert.equal(
    attrW(directChild(directChild(h3Pass2, "pPr"), "pStyle"), "val"),
    "Heading3",
    `${label} Heading3 must stay Heading3 after idempotent second pass`
  );

  // 10. Verify APA H4/H5 indentation, Table synthesis (from plain grid), and Note. italic normalization
  if (!customRule) {
  const apaSynthZip = new JSZip();
  apaSynthZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  apaSynthZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  apaSynthZip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
  );
  apaSynthZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
  );
  apaSynthZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Results</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Primary Analysis</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>Subgroup Trends</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading4"/></w:pPr><w:r><w:t>First Level Four Subsection</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading5"/></w:pPr><w:r><w:t>Deep Nested Subsection</w:t></w:r></w:p><w:p><w:r><w:t>Table 1</w:t></w:r></w:p><w:p><w:r><w:t>Summary Metrics Across Conditions</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="000000"/><w:left w:val="single" w:sz="4" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:color="000000"/><w:right w:val="single" w:sz="4" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:color="000000"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Group</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Score</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Control</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>88.4</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>Note. Unformatted single run note sentence.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`
  );
  const apaSynthIn = await apaSynthZip.generateAsync({ type: "nodebuffer" });
  const apaSynthOut = Buffer.from(
    await (
      await autoFixDocx(
        new File([apaSynthIn], "apa-h45.docx", {
          type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        }),
        rule
      )
    ).arrayBuffer()
  );
  const sZip = await JSZip.loadAsync(apaSynthOut);
  const sDoc = parser.parseFromString(await sZip.file("word/document.xml").async("text"), "application/xml");
  const sBody = sDoc.getElementsByTagNameNS(W_NS, "body")[0];
  const sPs = directChildren(sBody, "p");
  const h4P = sPs.find((p) => getParaText(p).includes("First Level Four"));
  const h5P = sPs.find((p) => getParaText(p).includes("Deep Nested"));
  const splitNoteP = sPs.find((p) => getParaText(p).includes("Unformatted single run note"));
  assert.equal(Number(attrW(directChild(directChild(h4P, "pPr"), "ind"), "firstLine")), 720);
  assert.equal(Number(attrW(directChild(directChild(h5P, "pPr"), "ind"), "firstLine")), 720);
  const noteRuns = directChildren(splitNoteP, "r").filter((r) => getParaText(r).length > 0);
  assert.equal(noteRuns[0].textContent, "Note.");
  assert.equal(checkRunItalic(noteRuns[0]), true);
  assert.equal(checkRunItalic(noteRuns[1]), false);
  const sTbl = directChildren(sBody, "tbl")[0];
  const sRows = directChildren(sTbl, "tr");
  for (const tc of directChildren(sRows[0], "tc")) {
    const tcb = directChild(directChild(tc, "tcPr"), "tcBorders");
    assert.equal(attrW(directChild(tcb, "top"), "val"), "single");
    assert.equal(attrW(directChild(tcb, "bottom"), "val"), "single");
    assert.equal(directChild(tcb, "left"), null);
  }
  for (const tc of directChildren(sRows[1], "tc")) {
    const tcb = directChild(directChild(tc, "tcPr"), "tcBorders");
    assert.equal(attrW(directChild(tcb, "bottom"), "val"), "single");
    assert.equal(directChild(tcb, "left"), null);
  }
  }

  return outBuf;
}

function assertCleanCorrections(corrections, label) {
  for (const c of corrections) {
    const joined = `${c.field} ${c.issue} ${c.resolution}`;
    assert.equal(
      /#none\b/i.test(joined),
      false,
      `${label} correction must never show #none: ${joined}`
    );
    assert.equal(
      /\btemplat\b/i.test(joined),
      false,
      `${label} correction must spell 'template', not 'templat': ${joined}`
    );
  }
}

async function verifyTemplateUasExtractionAndFix(tplBuf, reportBuf, label) {
  const analysis = await extractRuleFromTemplate(
    new File([tplBuf], "Template.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    { autoCorrectStructure: true }
  );
  assertCleanCorrections(analysis.corrections, label);
  const rule = analysis.rule;
  assert.equal(rule.justifyBody, true, `${label} extracted justifyBody must be true (Style[Normal] has both)`);
  assert.equal(rule.table?.fontSizePt, 11, `${label} extracted table fontSizePt must be 11`);
  assert.equal(rule.paper, "A4", `${label} extracted paper must be A4`);

  const maxPrintable = 11906 - Math.round(rule.marginsCm.left * 566.9291338583) - Math.round(rule.marginsCm.right * 566.9291338583);
  assert.ok(maxPrintable <= 8506, `${label} printable width should be <= 8506 twip, got ${maxPrintable}`);

  // A. Fix template itself & verify COVER spacing/bold + 5-col table 11pt + Style[Normal]=both
  const tplFixedBuf = Buffer.from(
    await (
      await autoFixDocx(
        new File([tplBuf], "Template_in.docx", {
          type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        }),
        rule
      )
    ).arrayBuffer()
  );
  const tplZip = await JSZip.loadAsync(tplFixedBuf);
  const tplDoc = parser.parseFromString(await tplZip.file("word/document.xml").async("text"), "application/xml");
  const tplStyles = parser.parseFromString(await tplZip.file("word/styles.xml").async("text"), "application/xml");
  const tplBody = tplDoc.getElementsByTagNameNS(W_NS, "body")[0];
  const tplChildren = directChildren(tplBody, "p");

  const getStyleNode = (sDoc, sid) => {
    for (const st of sDoc.getElementsByTagNameNS(W_NS, "style")) {
      if (attrW(st, "styleId") === sid) return st;
    }
    return null;
  };
  const tplNormal = getStyleNode(tplStyles, "Normal");
  assert.equal(
    attrW(directChild(directChild(tplNormal, "pPr"), "jc"), "val"),
    "both",
    `${label} Template output Style[Normal] must stay jc="both"`
  );

  // Verify Cover P[0..13] never crushed to before=40/after=100 & never injected b val="0"
  const algLine = tplChildren.find((p) => getParaText(p).includes("ALGORITHMS (TK13027)"));
  const judulLine = tplChildren.find((p) => getParaText(p).includes("Judul Proyek:"));
  const disusunLine = tplChildren.find((p) => getParaText(p).includes("Disusun oleh:"));
  const kelLine = tplChildren.find((p) => getParaText(p).includes("Kelompok"));
  const prodiLine = tplChildren.find((p) => getParaText(p).includes("PROGRAM STUDI"));
  assert.ok(algLine && judulLine && disusunLine && kelLine && prodiLine, `${label} Cover lines missing`);
  assert.equal(attrW(directChild(directChild(algLine, "pPr"), "spacing"), "after"), "720", `${label} ALGORITHMS after spacing altered`);
  assert.equal(attrW(directChild(directChild(kelLine, "pPr"), "spacing"), "after"), "240", `${label} Kelompok after spacing altered`);
  assert.equal(attrW(directChild(directChild(prodiLine, "pPr"), "spacing"), "before"), "2200", `${label} Prodi before spacing altered`);
  for (const covP of [algLine, judulLine, disusunLine, kelLine, prodiLine]) {
    const covSp = directChild(directChild(covP, "pPr"), "spacing");
    assert.ok(
      !(attrW(covSp, "before") === "40" && attrW(covSp, "after") === "100"),
      `${label} Cover spacing crushed to 40/100 on "${getParaText(covP)}"`
    );
    for (const r of directChildren(covP, "r")) {
      const rPr = directChild(r, "rPr");
      const bEl = rPr ? directChild(rPr, "b") : null;
      assert.notEqual(attrW(bEl, "val"), "0", `${label} Cover injected b="0" on "${getParaText(covP)}"`);
    }
  }
  assert.equal(isParaBold(judulLine, tplStyles), true, `${label} 'Judul Proyek:' lost bold`);
  assert.equal(isParaBold(disusunLine, tplStyles), true, `${label} 'Disusun oleh:' lost bold`);

  // All 3, 4, 5 column tables in template output must stay 11pt (sz="22")
  const tplTbls = directChildren(tplBody, "tbl");
  let verified5ColInTpl = 0;
  for (const tbl of tplTbls) {
    const rows = directChildren(tbl, "tr");
    const c0 = rows[0] ? directChildren(rows[0], "tc").length : 0;
    if (c0 < 3) continue;
    if (c0 >= 5) verified5ColInTpl++;
    for (const r of tbl.getElementsByTagNameNS(W_NS, "r")) {
      const t = getParaText(r).trim();
      if (!t) continue;
      const sz = attrW(directChild(directChild(r, "rPr"), "sz"), "val");
      assert.equal(sz, "22", `${label} Template ${c0}-col table run '${t}' shrunk to sz=${sz}`);
    }
  }
  assert.ok(verified5ColInTpl >= 3, `${label} Expected >= 3 5-col tables in Template`);

  // B. Fix report against extracted template rule & check Normal jc="both", body jc="both", TOC right tab <= 8504, 5-col table 11pt
  if (reportBuf) {
    const repFixedBuf = Buffer.from(
      await (
        await autoFixDocx(
          new File([reportBuf], "UAS_Report_rapi.docx", {
            type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          }),
          rule
        )
      ).arrayBuffer()
    );
    const repZip = await JSZip.loadAsync(repFixedBuf);
    const repDoc = parser.parseFromString(await repZip.file("word/document.xml").async("text"), "application/xml");
    const repStyles = parser.parseFromString(await repZip.file("word/styles.xml").async("text"), "application/xml");
    const repNormal = getStyleNode(repStyles, "Normal");
    assert.equal(
      attrW(directChild(directChild(repNormal, "pPr"), "jc"), "val"),
      "both",
      `${label} Report Style[Normal] must be jc="both"`
    );

    const repBody = repDoc.getElementsByTagNameNS(W_NS, "body")[0];
    const repPs = directChildren(repBody, "p");
    const repStyleCtx = parseStylesContext(repStyles);
    const numXml = repZip.file("word/numbering.xml")
      ? parser.parseFromString(await repZip.file("word/numbering.xml").async("text"), "application/xml")
      : null;
    const repBlocks = classifyDocumentBlocks(
      repBody.childNodes.filter((n) => n.nodeType === 1 && (n.localName === "p" || n.localName === "tbl")),
      rule,
      repStyleCtx,
      parseBulletNumKeys(numXml)
    );
    const narrativePs = repBlocks
      .filter((b) => {
        if (b.hasSoftBreak || b.text.length < 24 || /^\[.*\]$/.test(b.text)) return false;
        if (b.role === "list") return true;
        if (b.role === "body") {
          return !/^[A-Za-z0-9_ ()/.-]{2,42}:\s+\S/.test(b.text) && !/^(?:Catatan|Sisipkan)/i.test(b.text);
        }
        return false;
      })
      .map((b) => b.el);
    assert.ok(narrativePs.length >= 75, `${label} Expected >= 75 narrative body/list paragraphs, got ${narrativePs.length}`);
    for (const np of narrativePs) {
      assert.equal(
        attrW(directChild(directChild(np, "pPr"), "jc"), "val"),
        "both",
        `${label} Body paragraph must be JUSTIFY ("both"): "${getParaText(np).slice(0, 45)}"`
      );
    }

    // TOC right tab stop <= 8504 twip
    let checkedTocTabs = 0;
    for (const p of repPs) {
      const tabs = directChild(directChild(p, "pPr"), "tabs");
      if (!tabs) continue;
      for (const t of directChildren(tabs, "tab")) {
        if (attrW(t, "val") === "right" && attrW(t, "leader") === "dot") {
          const pos = Number(attrW(t, "pos") ?? 0);
          assert.ok(pos > 0 && pos <= 8504, `${label} TOC tab pos=${pos} exceeds A4 3-3 printable width 8504 twip`);
          checkedTocTabs++;
        }
      }
    }
    assert.ok(checkedTocTabs >= 15, `${label} Expected >= 15 TOC right tab stops`);

    // All 3, 4, 5 column data tables in report must be 11pt (sz="22")
    let verified5ColReport = 0;
    for (const tbl of directChildren(repBody, "tbl")) {
      const rows = directChildren(tbl, "tr");
      const c0 = rows[0] ? directChildren(rows[0], "tc").length : 0;
      if (c0 < 3) continue;
      if (c0 >= 5) verified5ColReport++;
      for (const r of tbl.getElementsByTagNameNS(W_NS, "r")) {
        const t = getParaText(r).trim();
        if (!t) continue;
        const sz = attrW(directChild(directChild(r, "rPr"), "sz"), "val");
        assert.equal(sz, "22", `${label} Report ${c0}-col table run '${t}' must stay 11pt (sz=22), got sz=${sz}`);
      }
    }
    assert.ok(verified5ColReport >= 20, `${label} Expected >= 20 5-col tables in UAS report`);

    // All Heading3 paragraphs must have left indent = 0
    let checkedH3Count = 0;
    for (const p of repPs) {
      const pPr = directChild(p, "pPr");
      const pStyle = attrW(directChild(pPr, "pStyle"), "val");
      if (pStyle === "Heading3") {
        checkedH3Count++;
        const leftInd = Number(attrW(directChild(pPr, "ind"), "left") ?? 0);
        assert.equal(
          leftInd,
          0,
          `${label} Heading3 paragraph "${getParaText(p)}" must have left=0, got ${leftInd}`
        );
      }
    }
    assert.ok(checkedH3Count >= 1, `${label} Expected >= 1 Heading3 paragraph in UAS report`);
    return repFixedBuf;
  }

  return tplFixedBuf;
}

async function verifySplitFeatureIsolationAndMetaFilter(synthMeidaBuf) {
  const baseSkripsi = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
  assert.ok(baseSkripsi);

  // Case A: ONLY apa-horizontal table border without APA caption / h3Italic
  const horizOnlyRule = {
    ...baseSkripsi,
    id: "custom-horiz-only",
    table: { fontSizePt: 10, headerFill: "none", borderStyle: "apa-horizontal" },
  };
  const outHoriz = Buffer.from(
    await (
      await autoFixDocx(
        new File([synthMeidaBuf], "horiz.docx", {
          type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        }),
        horizOnlyRule
      )
    ).arrayBuffer()
  );
  const hzZip = await JSZip.loadAsync(outHoriz);
  const hzStyles = parser.parseFromString(await hzZip.file("word/styles.xml").async("text"), "application/xml");
  const getSt = (sd, sid) => {
    for (const s of sd.getElementsByTagNameNS(W_NS, "style")) {
      if (attrW(s, "styleId") === sid) return s;
    }
    return null;
  };
  const hzCap = getSt(hzStyles, "Caption");
  assert.equal(attrW(directChild(directChild(hzCap, "pPr"), "jc"), "val"), "center", "apa-horizontal alone must keep Caption center");
  const hzH3 = getSt(hzStyles, "Heading3");
  const hzH3Italic = directChild(directChild(hzH3, "rPr"), "i");
  assert.ok(!hzH3Italic || attrW(hzH3Italic, "val") === "0", "apa-horizontal alone must NOT italicize Heading3");

  // Case B: ONLY h3Italic without apa-horizontal table or APA caption
  const h3ItalicOnlyRule = {
    ...baseSkripsi,
    id: "custom-h3-italic-only",
    headings: { ...baseSkripsi.headings, h3Italic: true, indentSubheadings: false },
  };
  const outH3It = Buffer.from(
    await (
      await autoFixDocx(
        new File([synthMeidaBuf], "h3it.docx", {
          type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        }),
        h3ItalicOnlyRule
      )
    ).arrayBuffer()
  );
  const hiZip = await JSZip.loadAsync(outH3It);
  const hiDoc = parser.parseFromString(await hiZip.file("word/document.xml").async("text"), "application/xml");
  const hiStyles = parser.parseFromString(await hiZip.file("word/styles.xml").async("text"), "application/xml");
  const hiH3It = directChild(directChild(getSt(hiStyles, "Heading3"), "rPr"), "i");
  assert.ok(hiH3It && attrW(hiH3It, "val") !== "0", "h3Italic=true must italicize Heading3");
  const hiCap = getSt(hiStyles, "Caption");
  assert.equal(attrW(directChild(directChild(hiCap, "pPr"), "jc"), "val"), "center", "h3Italic alone must keep Caption center");
  const firstDataTbl = directChildren(hiDoc.getElementsByTagNameNS(W_NS, "body")[0], "tbl").find(
    (tbl) => directChildren(tbl, "tr").length >= 3 && !/BAB\s+[I1]/i.test(getParaText(tbl))
  );
  if (firstDataTbl) {
    const tb = directChild(directChild(firstDataTbl, "tblPr"), "tblBorders");
    assert.equal(attrW(directChild(tb, "left"), "val"), "single", "h3Italic alone must keep grid table borders");
  }

  // Case C: templateExtractor meta-instruction filtering + lineRule="exact" (360 @ 12pt => 1.5x)
  const metaZip = new JSZip();
  metaZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  metaZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  metaZip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
  );
  metaZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
  );
  const exactBodyP = `<w:p><w:pPr><w:spacing w:line="360" w:lineRule="exact" w:after="120"/><w:ind w:firstLine="567"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>Paragraf isi utama dokumen akademik harus cukup panjang agar lolos filter dua puluh lima karakter dan memakai spasi tepat satu setengah baris.</w:t></w:r></w:p>`;
  metaZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:sz w:val="28"/><w:b/></w:rPr><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:sz w:val="26"/><w:b/></w:rPr><w:t>1.1 Latar Belakang</w:t></w:r></w:p>${exactBodyP}${exactBodyP}<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:sz w:val="44"/><w:b/></w:rPr><w:t>KETENTUAN PENULISAN</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:rPr><w:sz w:val="40"/><w:b/></w:rPr><w:t>2.1 Subbab Instruksi Besar</w:t></w:r></w:p><w:p><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="18"/></w:rPr><w:t>Catatan panduan penulisan ini sengaja berukuran kecil sembilan pt dan harus diabaikan oleh ekstraktor aturan.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:body></w:document>`
  );
  const metaBuf = await metaZip.generateAsync({ type: "nodebuffer" });
  const metaAnalysis = await extractRuleFromTemplate(
    new File([metaBuf], "meta-exact.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    { autoCorrectStructure: true }
  );
  assertCleanCorrections(metaAnalysis.corrections, "meta-exact");
  assert.equal(metaAnalysis.rule.fontFamily, "Times New Roman", "Meta zone Arial must not override TNR");
  assert.equal(metaAnalysis.rule.fontSizePt, 12, "Meta zone 9pt must not override 12pt");
  assert.equal(metaAnalysis.rule.lineSpacing, 1.5, "lineRule=exact 360@12pt must extract as 1.5x");
  assert.equal(metaAnalysis.rule.headings.h1Pt, 14, "KETENTUAN PENULISAN 22pt must not pollute h1Pt");
  assert.equal(metaAnalysis.rule.headings.h2Pt, 13, "Meta zone 20pt H2 must not pollute h2Pt");

  // Case D: skipped bodyChildren (<w:bookmarkStart>, <w:bookmarkEnd>, <w:sdt>) before H1 & DAFTAR PUSTAKA must not crash blocks[...] lookup
  const skippedZip = new JSZip();
  skippedZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  skippedZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  skippedZip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
  );
  skippedZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
  );
  const skippedNoise = [
    `<w:bookmarkStart w:id="0" w:name="_GoBack"/>`,
    `<w:bookmarkEnd w:id="0"/>`,
    `<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>SDT</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
    `<w:bookmarkStart w:id="1" w:name="_Ref1"/>`,
    `<w:bookmarkEnd w:id="1"/>`,
    `<w:bookmarkStart w:id="2" w:name="_Ref2"/>`,
    `<w:bookmarkEnd w:id="2"/>`,
    `<w:sdt><w:sdtPr/><w:sdtContent><w:p><w:r><w:t>SDT2</w:t></w:r></w:p></w:sdtContent></w:sdt>`,
  ].join("");
  skippedZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${skippedNoise}<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:sz w:val="28"/><w:b/></w:rPr><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>${exactBodyP}<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:bookmarkStart w:id="3" w:name="_Toc1"/><w:bookmarkEnd w:id="3"/><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:sz w:val="28"/><w:b/></w:rPr><w:t>BAB II PEMBAHASAN</w:t></w:r></w:p>${exactBodyP}<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:sz w:val="28"/><w:b/></w:rPr><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p><w:p><w:r><w:t>Author, A. (2024). Judul Referensi.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:body></w:document>`
  );
  const skippedBuf = await skippedZip.generateAsync({ type: "nodebuffer" });
  const skippedAnalysis = await extractRuleFromTemplate(
    new File([skippedBuf], "skipped-bookmarks.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    })
  );
  assert.equal(skippedAnalysis.rule.headings.h1PageBreak, true, "Skipped bodyChildren must not break h1PageBreak detection");
  assert.equal(skippedAnalysis.rule.bibliography?.pageBreakBefore, true, "Skipped bodyChildren must not break bibPageBreakBefore detection");
}

async function verifyPtaTemplateAndModes() {
  const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const z = new JSZip();
  z.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`
  );
  z.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  z.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/><Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></Relationships>`
  );
  z.file(
    "word/numbering.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="BAB %1"/><w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2.1"/><w:pPr><w:ind w:left="480" w:hanging="480"/></w:pPr></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2.%3.1"/><w:pPr><w:ind w:left="960" w:hanging="480"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`
  );
  z.file(
    "word/header1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}"><w:p><w:r><w:t>PTA Sistem Informasi 2025 Header</w:t></w:r></w:p></w:hdr>`
  );
  z.file(
    "word/footer1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W_NS}"><w:p><w:r><w:t>Halaman PTA Asli</w:t></w:r></w:p></w:ftr>`
  );
  z.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="240" w:after="120"/><w:ind w:left="720" w:hanging="720"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="20"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="160" w:after="100"/><w:ind w:left="480" w:hanging="480"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="100" w:after="60"/><w:ind w:left="960" w:hanging="480"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
  );

  const cleanBodyP = (txt) =>
    `<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>${txt}</w:t></w:r></w:p>`;
  const dirtyBodyP =
    `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr><w:t>Paragraf ini sengaja memakai huruf Arial dan perataan kiri agar terdeteksi sebagai narasi utama yang dirapikan mengikuti tipografi template.</w:t></w:r></w:p>`;

  const docXml = [
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`,
    `<w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:m="${M_NS}"><w:body>`,
    // Section 1: Cover with hidden HALAMAN JUDUL LUAR anchor & uppercase cover lines
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>SKRIPSI PERANCANGAN SISTEM INFORMASI</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>HALAMAN JUDUL LUAR</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>FAKULTAS TEKNIK</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>PRODI SISTEM INFORMASI</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr></w:p>`,
    // Section 2: Front-matter with distinct margins & header/footer
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>LEMBAR PENGESAHAN</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>KATA PENGANTAR</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1984" w:right="1701" w:bottom="1701" w:left="2268"/><w:pgNumType w:fmt="lowerRoman" w:start="2"/><w:titlePg/></w:sectPr></w:pPr></w:p>`,
    // Section 3: Headings with numPr + spacing, body, unstyled ALL-CAPS, math equations
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="240" w:after="120"/><w:ind w:left="720" w:hanging="720"/></w:pPr><w:r><w:t>PENDAHULUAN</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:ind w:left="480" w:hanging="480"/></w:pPr><w:r><w:t>Latar Belakang</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:pStyle w:val="Heading3"/><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr><w:ind w:left="960" w:hanging="480"/></w:pPr><w:r><w:t>Rumusan Masalah</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>FAKULTAS ILMU KOMPUTER</w:t></w:r></w:p>`,
    cleanBodyP("Penelitian ini membahas arsitektur sistem informasi terintegrasi pada perguruan tinggi untuk mendukung tata kelola akademik berbasis data secara berkelanjutan."),
    cleanBodyP("Pengujian dilakukan terhadap konsistensi pemodelan proses bisnis, integrasi basis data relasional, serta kehandalan layanan aplikasi selama simulasi operasional."),
    cleanBodyP("Hasil evaluasi menunjukkan bahwa standarisasi antarmuka antar modul mampu menekan tingkat kesalahan input pengguna serta mempercepat waktu respons sistem."),
    dirtyBodyP,
    `<w:p><w:r><w:t>Informasi rujukan dapat dibaca pada </w:t></w:r><w:hyperlink r:id="rId5"><w:r><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t>tautan eksternal</w:t></w:r></w:hyperlink><w:r><w:t> untuk detail lanjutan penelitian.</w:t></w:r></w:p>`,
    `<w:p/>`,
    `<w:p><m:oMathPara><m:oMath><m:r><m:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>E=mc^2</m:t></w:r></m:oMath></m:oMathPara></w:p>`,
    `<w:p><m:oMath><m:r><m:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>a+b=c</m:t></w:r></m:oMath><w:r><w:t> (1)</w:t></w:r></w:p>`,
    `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr></w:p>`,
    // Section 4: Landscape appendix table
    `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Kolom A</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Kolom B</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Nilai 1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Nilai 2</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
    `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr></w:p>`,
    // Section 5: Bibliography
    `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>`,
    `<w:p><w:r><w:t>Author, B. (2025). Penelitian Sistem Informasi. Penerbit Akademik.</w:t></w:r></w:p>`,
    `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>`,
    `</w:body></w:document>`,
  ].join("");
  z.file("word/document.xml", docXml);

  const ptaBuf = await z.generateAsync({ type: "nodebuffer" });
  const ptaFile = new File([ptaBuf], "Template_PTA_2025.docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });

  // A. Default extraction must be Mode Murni (OFF) with empty corrections
  const strictAnalysis = await extractRuleFromTemplate(ptaFile);
  assert.equal(strictAnalysis.rule.autoCorrectStructure, false, "Default extractRuleFromTemplate must set autoCorrectStructure=false");
  assert.equal(strictAnalysis.corrections.length, 0, "Mode Murni must emit 0 auto-corrections");
  assert.ok(strictAnalysis.rule.headings.h1Pt < strictAnalysis.rule.headings.h2Pt, "Mode Murni must retain the template's inverted heading sizes");

  const assertCommonPtaPreservation = async (outZip, modeLabel) => {
    const outDoc = parser.parseFromString(await outZip.file("word/document.xml").async("text"), "application/xml");
    const outStyles = parser.parseFromString(await outZip.file("word/styles.xml").async("text"), "application/xml");

    // 1. Equation preservation + Cambria Math intact
    const oMaths = Array.from(outDoc.getElementsByTagNameNS(M_NS, "oMath"));
    const oMathParas = Array.from(outDoc.getElementsByTagNameNS(M_NS, "oMathPara"));
    assert.ok(oMathParas.length >= 1, `${modeLabel}: oMathPara must not be deleted`);
    assert.ok(oMaths.length >= 2, `${modeLabel}: numbered + standalone oMath must both be preserved`);
    for (const rF of Array.from(outDoc.getElementsByTagNameNS(M_NS, "oMath")).flatMap((om) =>
      Array.from(om.getElementsByTagNameNS(W_NS, "rFonts"))
    )) {
      assert.equal(attrW(rF, "ascii"), "Cambria Math", `${modeLabel}: Cambria Math font in oMath must stay intact`);
    }

    // 2. Cover continuity across HALAMAN JUDUL LUAR (PRODI SISTEM INFORMASI must appear before first sectPr)
    const body = outDoc.getElementsByTagNameNS(W_NS, "body")[0];
    const children = directChildren(body, "p");
    const firstBreakIdx = children.findIndex((p) => {
      const pPr = directChild(p, "pPr");
      return Boolean(pPr && directChild(pPr, "sectPr"));
    });
    const prodiIdx = children.findIndex((p) => getParaText(p).includes("PRODI SISTEM INFORMASI"));
    const hiddenIdx = children.findIndex((p) => getParaText(p).includes("HALAMAN JUDUL LUAR"));
    assert.ok(firstBreakIdx > prodiIdx && prodiIdx > hiddenIdx, `${modeLabel}: Cover must not split before PRODI SISTEM INFORMASI across hidden HALAMAN JUDUL LUAR`);

    // 3. Heading1-3 numPr + ind + original spacing preserved in styles.xml & PENDAHULUAN para
    const expectedHeadings = [
      ["Heading1", "240", "120"],
      ["Heading2", "160", "100"],
      ["Heading3", "100", "60"],
    ];
    const stylesList = Array.from(outStyles.getElementsByTagNameNS(W_NS, "style"));
    for (const [id, before, after] of expectedHeadings) {
      const st = stylesList.find((s) => attrW(s, "styleId") === id);
      const pPr = st ? directChild(st, "pPr") : null;
      assert.ok(pPr && directChild(pPr, "numPr"), `${modeLabel}: Style[${id}] must preserve <w:numPr>`);
      assert.ok(pPr && directChild(pPr, "ind"), `${modeLabel}: Style[${id}] must preserve numbering <w:ind>`);
      const sp = pPr ? directChild(pPr, "spacing") : null;
      assert.equal(attrW(sp, "before"), before, `${modeLabel}: Style[${id}] spacing w:before preserved`);
      assert.equal(attrW(sp, "after"), after, `${modeLabel}: Style[${id}] spacing w:after preserved`);
    }
    const pendPara = children.find((p) => getParaText(p).trim() === "PENDAHULUAN");
    const pendPPr = pendPara ? directChild(pendPara, "pPr") : null;
    assert.ok(pendPPr && directChild(pendPPr, "numPr"), `${modeLabel}: PENDAHULUAN paragraph <w:numPr> preserved`);
    assert.equal(attrW(directChild(pendPPr, "ind"), "hanging"), "720", `${modeLabel}: Heading1 paragraph hanging indent preserved`);
    for (const [headingText, hanging] of [["Latar Belakang", "480"], ["Rumusan Masalah", "480"]]) {
      const heading = children.find((p) => getParaText(p).trim() === headingText);
      const headingPPr = heading ? directChild(heading, "pPr") : null;
      assert.ok(headingPPr && directChild(headingPPr, "numPr"), `${modeLabel}: ${headingText} paragraph <w:numPr> preserved`);
      assert.equal(attrW(directChild(headingPPr, "ind"), "hanging"), hanging, `${modeLabel}: ${headingText} hanging indent preserved`);
    }

    return { outDoc, outStyles, children };
  };

  // B. Mode OFF (Strict): sections, landscape, cover margins, header/footer, non-heading ALL-CAPS preserved; dirty body fixed
  const strictFixedBlob = await autoFixDocx(ptaFile, strictAnalysis.rule, { autoCorrectStructure: false });
  const strictZip = await JSZip.loadAsync(Buffer.from(await strictFixedBlob.arrayBuffer()));
  const { outDoc: strictDoc, outStyles: strictStyles, children: strictParas } = await assertCommonPtaPreservation(strictZip, "pta-mode-off");

  const strictSectPrs = Array.from(strictDoc.getElementsByTagNameNS(W_NS, "sectPr"));
  assert.equal(strictSectPrs.length, 5, "pta-mode-off: 5 sections must stay intact");
  assert.equal(strictSectPrs.filter((sectPr) => directChild(sectPr, "headerReference")).length, 3, "pta-mode-off: section header references preserved");
  assert.equal(strictSectPrs.filter((sectPr) => directChild(sectPr, "footerReference")).length, 3, "pta-mode-off: section footer references preserved");
  assert.equal(attrW(directChild(strictSectPrs[1], "pgNumType"), "fmt"), "lowerRoman", "pta-mode-off: section page numbering format preserved");
  assert.ok(directChild(strictSectPrs[1], "titlePg"), "pta-mode-off: titlePg section property preserved");
  assert.ok(strictParas.some((p) => getParaText(p) === "" && !directChild(directChild(p, "pPr"), "sectPr")), "pta-mode-off: blank paragraphs are not deleted");
  const strictNormal = Array.from(strictStyles.getElementsByTagNameNS(W_NS, "style")).find((s) => attrW(s, "styleId") === "Normal");
  const strictNormalRPr = directChild(strictNormal, "rPr");
  const strictNormalPPr = directChild(strictNormal, "pPr");
  assert.equal(attrW(directChild(strictNormalRPr, "rFonts"), "ascii"), "Times New Roman", "pta-mode-off: Normal style font is normalized");
  assert.equal(
    attrW(directChild(strictNormalRPr, "sz"), "val"),
    String(Math.round(strictAnalysis.rule.fontSizePt * 2)),
    "pta-mode-off: Normal style size follows the extracted template font size"
  );
  assert.equal(attrW(directChild(strictNormalPPr, "spacing"), "line"), "360", "pta-mode-off: Normal style spacing remains unchanged");
  assert.equal(attrW(directChild(strictNormalPPr, "ind"), "firstLine"), "567", "pta-mode-off: Normal style indent remains unchanged");
  const strictMathParagraph = strictParas.find((p) => p.getElementsByTagNameNS(M_NS, "oMath").length > 0);
  assert.ok(strictMathParagraph && !directChild(strictMathParagraph, "pPr"), "pta-mode-off: equation paragraph markup remains untouched");
  const strictCovMar = directChild(strictSectPrs[0], "pgMar");
  assert.equal(attrW(strictCovMar, "top"), "2268", "pta-mode-off: Cover custom top margin preserved");
  const strictLandPgSz = directChild(strictSectPrs[3], "pgSz");
  assert.equal(attrW(strictLandPgSz, "orient"), "landscape", "pta-mode-off: Section 4 landscape preserved");
  assert.equal(attrW(strictLandPgSz, "w"), "16838", "pta-mode-off: Section 4 landscape width preserved");

  const hdrXml = await strictZip.file("word/header1.xml").async("text");
  const ftrXml = await strictZip.file("word/footer1.xml").async("text");
  assert.ok(hdrXml.includes("PTA Sistem Informasi 2025 Header"), "pta-mode-off: Original header1.xml untouched");
  assert.ok(ftrXml.includes("Halaman PTA Asli"), "pta-mode-off: Original footer1.xml untouched");

  for (const institutionText of [
    "FAKULTAS TEKNIK",
    "PRODI SISTEM INFORMASI",
    "FAKULTAS ILMU KOMPUTER",
  ]) {
    const institutionP = strictParas.find((p) => getParaText(p).includes(institutionText));
    assert.ok(institutionP, `pta-mode-off: ${institutionText} paragraph must remain present`);
    const institutionPPr = directChild(institutionP, "pPr");
    const institutionStyle = attrW(
      directChild(institutionPPr, "pStyle"),
      "val"
    ) ?? "";
    assert.notEqual(
      institutionStyle,
      "Heading1",
      `pta-mode-off: ${institutionText} must NOT be forced to Heading1`
    );
  }

  const cleanedDirtyP = strictParas.find((p) => getParaText(p).includes("Paragraf ini sengaja memakai"));
  const cleanedDirtyJc = attrW(directChild(directChild(cleanedDirtyP, "pPr"), "jc"), "val");
  assert.equal(cleanedDirtyJc, "both", "pta-mode-off: Dirty body narrative paragraph alignment fixed to template both");
  const cleanedDirtyFont = attrW(
    directChild(directChild(directChild(cleanedDirtyP, "r"), "rPr"), "rFonts"),
    "ascii"
  );
  assert.equal(cleanedDirtyFont, "Times New Roman", "pta-mode-off: Dirty body narrative font fixed to template Times New Roman");

  const strictAuditAfterFix = await auditDocx(
    new File([await strictFixedBlob.arrayBuffer()], "pta-strict-fixed.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    strictAnalysis.rule
  );
  assert.equal(
    strictAuditAfterFix.score,
    100,
    `pta-mode-off: strict-mode auto-fix output must audit at 100%; issues: ${JSON.stringify(strictAuditAfterFix.issues)}`
  );
  assert.equal(
    strictAuditAfterFix.issues.filter((issue) => issue.autoFixable).length,
    0,
    "pta-mode-off: strict-mode re-audit must have no remaining Auto-Fix findings"
  );

  // C. Mode ON (Auto-Correct): protections still hold when full Auto-Correct runs
  const autoAnalysis = await extractRuleFromTemplate(ptaFile, { autoCorrectStructure: true });
  assert.equal(autoAnalysis.rule.autoCorrectStructure, true, "Mode Auto-Correct sets autoCorrectStructure=true");
  assert.ok(autoAnalysis.rule.headings.h1Pt >= autoAnalysis.rule.headings.h2Pt, "Auto-Correct must normalize inverted heading sizes");
  const autoFixedBlob = await autoFixDocx(ptaFile, autoAnalysis.rule, { autoCorrectStructure: true });
  const autoZip = await JSZip.loadAsync(Buffer.from(await autoFixedBlob.arrayBuffer()));
  await assertCommonPtaPreservation(autoZip, "pta-mode-on");
}

async function verifyKpStrictTypography() {
  const templateBuf = await createKpTypographyDocx("Times New Roman");
  const targetBuf = await createKpTypographyDocx("Calibri", { target: true });
  const templateFile = new File([templateBuf], "Template_KP.docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const analysis = await extractRuleFromTemplate(templateFile, {
    autoCorrectStructure: false,
  });
  assert.equal(analysis.rule.fontFamily, "Times New Roman");
  assert.equal(analysis.rule.firstLineIndentCm, 1.5);
  assert.equal(analysis.rule.table?.fontSizePt, 11);

  const strictRule = { ...analysis.rule, autoCorrectStructure: false };
  const targetFile = new File([targetBuf], "target-kp.docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const initialZip = await JSZip.loadAsync(targetBuf);
  const initialDoc = parser.parseFromString(
    await initialZip.file("word/document.xml").async("text"),
    "application/xml"
  );
  const initialStyles = parser.parseFromString(
    await initialZip.file("word/styles.xml").async("text"),
    "application/xml"
  );
  const initialBody = initialDoc.getElementsByTagNameNS(W_NS, "body")[0];
  const classifiedBefore = classifyDocumentBlocks(
    initialBody.childNodes.filter((node) => node.nodeType === 1),
    strictRule,
    parseStylesContext(initialStyles)
  );
  assert.equal(
    classifiedBefore.find((block) => block.text.includes("Tabel 1.1"))?.role,
    "toc-entry",
    "KP multi-line Daftar Tabel must classify as toc-entry"
  );

  const fixedBlob = await autoFixDocx(targetFile, strictRule, {
    autoCorrectStructure: false,
  });
  const fixedBuf = Buffer.from(await fixedBlob.arrayBuffer());
  const fixedZip = await JSZip.loadAsync(fixedBuf);
  const fixedDoc = parser.parseFromString(
    await fixedZip.file("word/document.xml").async("text"),
    "application/xml"
  );
  const fixedStyles = parser.parseFromString(
    await fixedZip.file("word/styles.xml").async("text"),
    "application/xml"
  );
  const defaults = fixedStyles.getElementsByTagNameNS(W_NS, "docDefaults")[0];
  const defaultsRPr = directChild(directChild(defaults, "rPrDefault"), "rPr");
  const defaultsFonts = directChild(defaultsRPr, "rFonts");
  assert.equal(attrW(defaultsFonts, "ascii"), "Times New Roman");
  for (const attr of ["asciiTheme", "hAnsiTheme", "csTheme", "eastAsiaTheme"]) {
    assert.equal(attrW(defaultsFonts, attr), null, `docDefaults ${attr} must be removed`);
  }
  assert.equal(attrW(directChild(defaultsRPr, "sz"), "val"), "24");
  assert.equal(attrW(directChild(defaultsRPr, "szCs"), "val"), "24");

  const styleList = Array.from(fixedStyles.getElementsByTagNameNS(W_NS, "style"));
  for (const id of ["Normal", "Heading1", "Heading2", "Heading3", "Heading4", "ListParagraph", "Caption"]) {
    const style = styleList.find((item) => attrW(item, "styleId") === id);
    assert.ok(style, `${id} style must exist`);
    const rPr = directChild(style, "rPr");
    const rFonts = directChild(rPr, "rFonts");
    assert.equal(attrW(rFonts, "ascii"), "Times New Roman", `${id} font normalized`);
    assert.equal(attrW(directChild(rPr, "color"), "val"), "000000", `${id} color normalized`);
    if (id === "Heading1") {
      const pPr = directChild(style, "pPr");
      assert.ok(directChild(pPr, "numPr"), "strict mode preserves Heading1 style numbering");
      assert.equal(attrW(directChild(pPr, "ind"), "left"), "720");
      assert.equal(attrW(directChild(pPr, "ind"), "hanging"), "360");
    }
  }

  const bodyChildren = directChildren(fixedDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
  const tocPara = bodyChildren.find((p) => getParaText(p).includes("Tabel 1.1"));
  assert.ok(tocPara);
  const tocSpacing = directChild(directChild(tocPara, "pPr"), "spacing");
  assert.equal(attrW(tocSpacing, "line"), "240", "TOC line spacing must remain untouched, not become 480");
  const fixedStylesCtx = parseStylesContext(fixedStyles);
  const fixedBody = fixedDoc.getElementsByTagNameNS(W_NS, "body")[0];
  const classifiedAfter = classifyDocumentBlocks(
    fixedBody.childNodes.filter((node) => node.nodeType === 1),
    strictRule,
    fixedStylesCtx
  );
  assert.equal(
    classifiedAfter.find((block) => block.text.includes("Tabel 1.1"))?.role,
    "toc-entry",
    "formatted multi-line Daftar Tabel remains toc-entry"
  );
  const table = directChildren(
    fixedDoc.getElementsByTagNameNS(W_NS, "body")[0],
    "tbl"
  )[0];
  const tableRun = table.getElementsByTagNameNS(W_NS, "r")[0];
  const tableRPr = directChild(tableRun, "rPr");
  assert.equal(attrW(directChild(tableRPr, "rFonts"), "ascii"), "Times New Roman");
  assert.equal(attrW(directChild(tableRPr, "sz"), "val"), "22");
  const caption = bodyChildren.find((p) => getParaText(p).startsWith("Gambar 1.1"));
  const captionRunProps = directChild(directChildren(caption, "r")[0], "rPr");
  assert.equal(attrW(directChild(captionRunProps, "rFonts"), "ascii"), "Times New Roman");
  assert.equal(
    attrW(directChild(captionRunProps, "sz"), "val"),
    String(Math.round((strictRule.caption?.fontSizePt ?? strictRule.fontSizePt) * 2))
  );
  assert.equal(attrW(directChild(captionRunProps, "color"), "val"), "000000");
  const continuation = bodyChildren.find((p) => getParaText(p).includes("paragraf lanjutan"));
  assert.equal(
    attrW(directChild(directChild(continuation, "pPr"), "ind"), "firstLine"),
    "850",
    "strict mode applies extracted 1.5 cm first-line indent to subsequent body paragraphs"
  );

  const audit = await auditDocx(
    new File([fixedBuf], "target-kp-strict-fixed.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
    strictRule
  );
  assert.equal(
    audit.score,
    100,
    `KP strict typography output audits at 100%; issues: ${JSON.stringify(audit.issues)}`
  );
  assert.equal(
    audit.issues.filter((issue) => issue.autoFixable).length,
    0,
    "KP strict typography output has no remaining auto-fix findings"
  );
}

async function verifyCustomNumberedHeadingIndent(buf) {
  const baseRule = FORMAT_PRESETS.find((r) => r.id === "apa-standar");
  assert.ok(baseRule, "apa-standar preset must exist for custom numbering regression");
  const rule = {
    ...baseRule,
    hasCoverPage: false,
    noFirstLineIndentAfterHeading: true,
    headings: {
      ...baseRule.headings,
      indentBodyUnderSubheadings: false,
    },
  };
  const inputZip = await JSZip.loadAsync(buf);
  const inputDoc = parser.parseFromString(
    await inputZip.file("word/document.xml").async("text"),
    "application/xml"
  );
  const stylesDoc = parser.parseFromString(
    await inputZip.file("word/styles.xml").async("text"),
    "application/xml"
  );
  const numberingDoc = parser.parseFromString(
    await inputZip.file("word/numbering.xml").async("text"),
    "application/xml"
  );
  const numberingMap = parseNumberingMap(numberingDoc);
  assert.equal(numberingMap.get("9:0")?.lvlText, "%1.4.1");
  assert.equal(numberingMap.get("9:0")?.leftTwip, 720);
  assert.equal(numberingMap.get("9:0")?.hangingTwip, 360);
  const styleCtx = parseStylesContext(stylesDoc);
  const body = inputDoc.getElementsByTagNameNS(W_NS, "body")[0];
  const blocks = classifyDocumentBlocks(
    body.childNodes.filter((node) => node.nodeType === 1),
    rule,
    styleCtx,
    parseBulletNumKeys(numberingDoc),
    numberingDoc
  );
  assert.equal(
    blocks.find((block) => block.text.trim() === "Tujuan")?.role,
    "h3",
    "Bold custom-numbered %1.4.1 heading should classify as h3"
  );
  for (const listText of [
    "Poin utama",
    "Item non-bold",
    "Penjelasan ini merupakan uraian panjang bernomor",
  ]) {
    assert.equal(
      blocks.find((block) => block.text.startsWith(listText))?.role,
      "list",
      `${listText} should remain a numbered list, not a heading`
    );
  }

  for (const autoCorrectStructure of [false, true]) {
    const modeRule = { ...rule, autoCorrectStructure };
    const fixedBlob = await autoFixDocx(
      new File([buf], `custom-numbered-${autoCorrectStructure}.docx`, {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }),
      modeRule
    );
    const fixedBuf = Buffer.from(await fixedBlob.arrayBuffer());
    const fixedFile = new File([fixedBuf], "custom-numbered-fixed.docx", {
      type: fixedBlob.type,
    });
    const fixedZip = await JSZip.loadAsync(fixedBuf);
    const fixedDoc = parser.parseFromString(
      await fixedZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const fixedBody = fixedDoc.getElementsByTagNameNS(W_NS, "body")[0];
    const bodyPara = directChildren(fixedBody, "p").find((p) =>
      getParaText(p).startsWith("Penelitian ini bertujuan")
    );
    assert.ok(bodyPara, `Body paragraph missing in autoCorrectStructure=${autoCorrectStructure}`);
    const bodyInd = directChild(directChild(bodyPara, "pPr"), "ind");
    assert.equal(
      Number(attrW(bodyInd, "left")),
      360,
      `Body paragraph must align with custom H3 number in autoCorrectStructure=${autoCorrectStructure}`
    );
    assert.equal(
      Number(attrW(bodyInd, "firstLine") ?? 0),
      0,
      `First body paragraph after custom H3 must not indent in autoCorrectStructure=${autoCorrectStructure}`
    );

    const audit = await auditDocx(fixedFile, modeRule);
    assert.equal(
      audit.issues.some((issue) => issue.id === "alignment"),
      false,
      `Re-audit should not report an alignment false positive in autoCorrectStructure=${autoCorrectStructure}: ${JSON.stringify(audit.issues.filter((issue) => issue.id === "alignment"))}`
    );
  }
}

async function verifyForeignTermDetectorAndItalicizer(synthPaperBuf) {
  // A. Linguistic unit checks
  const s1 =
    "Metode machine learning dan deep learning diterapkan pada database serta cloud computing menggunakan framework Next.js, JavaScript, dan API HTML.";
  const spans1 = findForeignSpans(s1).map((s) => s.term.toLowerCase());
  assert.ok(spans1.includes("machine learning"), `Expected 'machine learning', got ${JSON.stringify(spans1)}`);
  assert.ok(spans1.includes("deep learning"), `Expected 'deep learning', got ${JSON.stringify(spans1)}`);
  assert.ok(spans1.includes("database"), `Expected 'database', got ${JSON.stringify(spans1)}`);
  assert.ok(spans1.includes("cloud computing"), `Expected 'cloud computing', got ${JSON.stringify(spans1)}`);
  assert.ok(spans1.includes("framework"), `Expected 'framework', got ${JSON.stringify(spans1)}`);
  for (const forbidden of ["metode", "dan", "serta", "next.js", "javascript", "api", "html"]) {
    assert.equal(spans1.includes(forbidden), false, `Must NOT flag '${forbidden}' as foreign`);
  }

  const s2 =
    'Berkas dapat di-download dari server-nya atau https://example.com/cloud-storage sesuai studi ("Analisis Kualitas Layanan"). According to Smith, "Software engineering improves operational efficiency over time."';
  const spans2 = findForeignSpans(s2).map((s) => s.term);
  assert.ok(spans2.includes("download"), `Hybrid di-download must extract only 'download', got ${JSON.stringify(spans2)}`);
  assert.ok(spans2.includes("server"), `Hybrid server-nya must extract only 'server', got ${JSON.stringify(spans2)}`);
  assert.equal(spans2.some((t) => /di-download|server-nya/i.test(t)), false, "Indonesian affixes must not be included in foreign span");
  assert.equal(spans2.some((t) => /example\.com/i.test(t)), false, "URL must not be flagged as foreign");
  assert.equal(spans2.some((t) => /Analisis Kualitas/i.test(t)), false, "Indonesian quoted title must not be flagged");
  assert.ok(
    spans2.some((t) => /Software engineering improves operational efficiency over time/i.test(t)),
    `Full foreign sentence must be detected as one span, got ${JSON.stringify(spans2)}`
  );

  // Unquoted English sentence between two Indonesian sentences
  const sUnquoted =
    "Sistem ini sudah diuji. Rapid software development improves organizational agility and user satisfaction significantly. Oleh sebab itu, implementasi dilanjutkan.";
  const spansUnq = findForeignSpans(sUnquoted).map((s) => s.term);
  assert.ok(
    spansUnq.some((t) =>
      /Rapid software development improves organizational agility and user satisfaction significantly/i.test(t)
    ),
    `Unquoted foreign sentence between Indonesian sentences must be detected cleanly, got ${JSON.stringify(spansUnq)}`
  );
  assert.equal(spansUnq.length, 1, `Indonesian flanking sentences must stay plain, got ${JSON.stringify(spansUnq)}`);

  // KBBI loanwords must remain plain upright
  const sKbbi = "Data sistem analisis efektif validitas modern optimal fokus status model.";
  assert.equal(findForeignSpans(sKbbi).length, 0, `KBBI loanwords must yield 0 foreign spans, got ${JSON.stringify(findForeignSpans(sKbbi))}`);
  assert.equal(isIndonesianText([s1, s2, sKbbi]), true, "Indonesian sample detection");

  // B. End-to-end OOXML audit + autoFix + run splitting + 2x idempotency
  const z = new JSZip();
  z.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  z.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  z.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style></w:styles>`
  );
  z.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>PENDAHULUAN</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:r><w:t xml:space="preserve">Penelitian ini memakai pendekatan machine learning dalam sistem informasi untuk menganalisis </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">sangat penting</w:t></w:r><w:r><w:t xml:space="preserve"> dan </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">perhatikan</w:t></w:r><w:r><w:t xml:space="preserve"> alur </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">workflow</w:t></w:r><w:r><w:t xml:space="preserve"> beserta file yang dapat di-download dari database.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:r><w:t xml:space="preserve">Menurut pakar, "Software engineering improves operational reliability across distributed teams." pada pengembangan perangkat lunak.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:r><w:t xml:space="preserve">Implementasi sistem dilakukan menggunakan HTML, JavaScript, serta dokumentasi https://example.com/cloud untuk integrasi layanan.</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
      `</w:body></w:document>`
  );

  const inBuf = await z.generateAsync({ type: "nodebuffer" });
  const inFile = new File([inBuf], "laporan-asing.docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  const skripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
  assert.equal(skripsiRule.italicizeForeignTerms, true, "skripsi-4433 must enable italicizeForeignTerms");

  const auditBefore = await auditDocx(inFile, skripsiRule);
  const foreignIssueBefore = auditBefore.issues.find((i) => i.id === "foreign-italic");
  assert.ok(foreignIssueBefore, `Expected 'foreign-italic' audit issue before fix, got ${JSON.stringify(auditBefore.issues)}`);
  assert.equal(foreignIssueBefore.autoFixable, true);
  assert.equal(
    foreignIssueBefore.examples.some((ex) => ex.toLowerCase() === "workflow"),
    false,
    "Already-italic 'workflow' must not be reported as unitalicized"
  );

  const fixedBlob = await autoFixDocx(inFile, skripsiRule);
  const fixedBuf = Buffer.from(await fixedBlob.arrayBuffer());
  const fixedFile = new File([fixedBuf], "laporan-asing_rapi.docx", { type: fixedBlob.type });
  const auditAfter = await auditDocx(fixedFile, skripsiRule);
  assert.equal(
    auditAfter.issues.some((i) => i.id === "foreign-italic"),
    false,
    `Re-audit after fix must clear 'foreign-italic', got ${JSON.stringify(auditAfter.issues)}`
  );

  const fixedZip = await JSZip.loadAsync(fixedBuf);
  const fixedDoc = parser.parseFromString(await fixedZip.file("word/document.xml").async("text"), "application/xml");
  const fixedPs = directChildren(fixedDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");

  const isRunItalic = (r) => {
    const rPr = directChild(r, "rPr");
    const it = rPr ? directChild(rPr, "i") : null;
    if (!it) return false;
    const v = attrW(it, "val");
    return v !== "0" && v !== "false";
  };

  const p1Para = fixedPs.find((p) => getParaText(p).includes("machine learning"));
  assert.ok(p1Para, "Missing first body paragraph");
  const runsP1 = directChildren(p1Para, "r");
  const findChunks = (runs, needle) =>
    runs.filter((r) => getParaText(r).includes(needle));

  for (const foreignNeedle of ["machine learning", "workflow", "download", "database"]) {
    const matches = findChunks(runsP1, foreignNeedle);
    assert.ok(matches.length >= 1, `Missing run chunk for '${foreignNeedle}'`);
    for (const m of matches) {
      assert.equal(isRunItalic(m), true, `Foreign term '${foreignNeedle}' must be italic (got '${getParaText(m)}')`);
    }
  }
  const boldKeep = findChunks(runsP1, "sangat penting")[0];
  assert.ok(boldKeep, "Bold Indonesian phrase must survive splitting");
  assert.equal(isRunItalic(boldKeep), false, "Bold Indonesian phrase must remain non-italic");
  assert.ok(directChild(directChild(boldKeep, "rPr"), "b"), "Bold Indonesian phrase must keep bold");

  const authorItalKeep = findChunks(runsP1, "perhatikan")[0];
  assert.ok(authorItalKeep && isRunItalic(authorItalKeep), "Author-italicized Indonesian emphasis must remain italic");

  const p2Para = fixedPs.find((p) => getParaText(p).includes("Menurut pakar"));
  assert.ok(p2Para, "Missing quoted English sentence paragraph");
  const runsP2 = directChildren(p2Para, "r");
  const sentChunk = runsP2.find((r) => getParaText(r).includes("Software engineering improves"));
  assert.ok(sentChunk && isRunItalic(sentChunk), "Quoted full English sentence must be italic");
  const prefixId = runsP2.find((r) => getParaText(r).includes("Menurut pakar"));
  assert.ok(prefixId && !isRunItalic(prefixId), "Indonesian lead-in 'Menurut pakar' must remain non-italic");

  const p3Para = fixedPs.find((p) => getParaText(p).includes("https://example.com/cloud"));
  assert.ok(p3Para, "Missing URL paragraph");
  const runsP3 = directChildren(p3Para, "r");
  for (const protectedToken of ["HTML", "JavaScript", "https://example.com/cloud"]) {
    const m = runsP3.find((r) => getParaText(r).includes(protectedToken));
    assert.ok(m && !isRunItalic(m), `Protected token '${protectedToken}' must remain non-italic`);
  }

  // 2x idempotency on foreign italic runs
  const fixed2Blob = await autoFixDocx(fixedFile, skripsiRule);
  const fixed2Doc = parser.parseFromString(
    await (await JSZip.loadAsync(Buffer.from(await fixed2Blob.arrayBuffer()))).file("word/document.xml").async("text"),
    "application/xml"
  );
  assert.equal(
    fixed2Doc.getElementsByTagNameNS(W_NS, "r").length,
    fixedDoc.getElementsByTagNameNS(W_NS, "r").length,
    "2x autoFix pass must not keep splitting runs"
  );

  // Mode Murni template extraction on Indonesian document must preserve italicizeForeignTerms & fix terms without breaking layout
  const extractedInd = await extractRuleFromTemplate(inFile);
  assert.equal(extractedInd.rule.italicizeForeignTerms, true, "Indonesian template extraction must enable italicizeForeignTerms");
  const strictFixedBlob = await autoFixDocx(inFile, extractedInd.rule, { autoCorrectStructure: false });
  const strictAudit = await auditDocx(
    new File([Buffer.from(await strictFixedBlob.arrayBuffer())], "strict-ind.docx", { type: fixedBlob.type }),
    extractedInd.rule
  );
  assert.equal(strictAudit.issues.some((i) => i.id === "foreign-italic"), false, "Mode Murni must also italicize foreign terms when enabled");

  // English manuscript protection: even if italicizeForeignTerms=true is forced, English doc must NOT be modified by foreign italicizer
  const englishForcedRule = { ...FORMAT_PRESETS.find((r) => r.id === "apa-standar"), italicizeForeignTerms: true };
  const engFile = new File([synthPaperBuf], "english-paper.docx", { type: fixedBlob.type });
  const engAudit = await auditDocx(engFile, englishForcedRule);
  assert.equal(
    engAudit.issues.some((i) => i.id === "foreign-italic"),
    false,
    "English document must NEVER trigger Indonesian foreign-term detector"
  );
}

async function verifySurgicalEditor() {
  const M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
  const DOCX_MIME =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

  const z = new JSZip();
  z.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  z.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  z.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
  );
  z.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}" xmlns:m="${M_NS}"><w:body>` +
      // P0: Heading2 with numPr + ind + spacing + bookmark + instr/del ignored
      `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:spacing w:before="120" w:after="60"/><w:ind w:left="480" w:hanging="480"/><w:jc w:val="left"/></w:pPr><w:bookmarkStart w:id="10" w:name="_Ref10"/><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:sz w:val="24"/></w:rPr><w:t>Latar </w:t><w:t>Belakang</w:t></w:r><w:del><w:r><w:delText>Lama</w:delText></w:r></w:del><w:bookmarkEnd w:id="10"/></w:p>` +
      // P1: Leftover template placeholder to delete
      `<w:p><w:pPr><w:spacing w:after="120"/></w:pPr><w:r><w:t>[Catatan: Hapus panduan template ini]</w:t></w:r></w:p>` +
      // P2: Editable paragraph whose pPr has outlineLvl & rPr before jc is inserted
      `<w:p><w:pPr><w:ind w:firstLine="567"/><w:outlineLvl w:val="8"/><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>Paragraf untuk uji perataan schema order.</w:t></w:r></w:p>` +
      // P3: Locked math paragraph (<m:oMath>)
      `<w:p><m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath></w:p>` +
      // P4: Locked sectPr paragraph
      `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>` +
      // P5: Locked drawing paragraph
      `<w:p><w:r><w:drawing/></w:r></w:p>` +
      // P6: Locked hyperlink paragraph
      `<w:p><w:hyperlink r:id="rId9"><w:r><w:t>https://example.com</w:t></w:r></w:hyperlink></w:p>` +
      // P7: Locked field char + instrText paragraph
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>` +
      `</w:body></w:document>`
  );

  const initialBlob = new Blob([await z.generateAsync({ type: "nodebuffer" })], {
    type: DOCX_MIME,
  });

  // 0. Inspect metadata & safety locks
  const metas = await inspectEditableParagraphs(initialBlob);
  assert.equal(metas.length, 8, "Must inspect all 8 direct <w:p> children");
  assert.equal(metas[0].text, "Latar Belakang", "Visible text ignores <w:delText>");
  assert.equal(metas[0].editable, true);
  assert.equal(metas[0].deletable, true);
  assert.equal(metas[2].align, "both", "Unset direct jc falls back to Normal style align='both'");

  for (const [idx, label] of [
    [3, "oMath"],
    [4, "sectPr"],
    [5, "drawing"],
    [6, "hyperlink"],
    [7, "fldChar"],
  ]) {
    assert.equal(metas[idx].editable, false, `Paragraph ${idx} (${label}) must be locked editable=false`);
    assert.equal(metas[idx].deletable, false, `Paragraph ${idx} (${label}) must be locked deletable=false`);
    assert.ok(metas[idx].lockReason && metas[idx].lockReason.length > 5, `Paragraph ${idx} (${label}) must provide lockReason`);
  }

  // 1. replace-text preserving <w:pPr> (Heading2, numPr, ind, spacing), bookmarks, rPr, xml:space="preserve", \n -> <w:br/>
  const afterReplaceBlob = await applySurgicalEdit(initialBlob, {
    paragraphIndex: 0,
    action: "replace-text",
    text: "  Baris Satu \nBaris Dua  ",
  });
  const repZip = await JSZip.loadAsync(Buffer.from(await afterReplaceBlob.arrayBuffer()));
  const repDoc = parser.parseFromString(await repZip.file("word/document.xml").async("text"), "application/xml");
  const repBody = repDoc.getElementsByTagNameNS(W_NS, "body")[0];
  const repPs = directChildren(repBody, "p");
  const p0 = repPs[0];
  const p0PPr = directChild(p0, "pPr");
  assert.equal(attrW(directChild(p0PPr, "pStyle"), "val"), "Heading2", "replace-text preserves Heading2 pStyle");
  assert.ok(directChild(p0PPr, "numPr"), "replace-text preserves <w:numPr>");
  assert.equal(attrW(directChild(p0PPr, "ind"), "left"), "480", "replace-text preserves <w:ind>");
  assert.ok(directChild(p0, "bookmarkStart") && directChild(p0, "bookmarkEnd"), "replace-text preserves bookmark markers");
  const p0Runs = directChildren(p0, "r");
  assert.equal(p0Runs.length, 1, "replace-text emits single clean run");
  const p0RPr = directChild(p0Runs[0], "rPr");
  assert.equal(attrW(directChild(p0RPr, "rFonts"), "ascii"), "Times New Roman", "replace-text clones font");
  assert.ok(directChild(p0RPr, "b"), "replace-text clones bold");
  assert.equal(attrW(directChild(p0RPr, "sz"), "val"), "24", "replace-text clones font size");
  const p0Ts = directChildren(p0Runs[0], "t");
  assert.equal(p0Ts.length, 2, "Multi-line replace splits into two <w:t> nodes");
  assert.equal(p0Ts[0].textContent, "  Baris Satu ");
  assert.equal(p0Ts[1].textContent, "Baris Dua  ");
  assert.equal(p0Ts[0].getAttributeNS("http://www.w3.org/XML/1998/namespace", "space"), "preserve", "Preserve xml:space");
  assert.equal(directChildren(p0Runs[0], "br").length, 1, "\\n produces <w:br/> element");

  // 2. set-align inserts <w:jc> in valid PPR_SEQUENCE order before <w:outlineLvl> & <w:rPr>
  const afterAlignBlob = await applySurgicalEdit(afterReplaceBlob, {
    paragraphIndex: 2,
    action: "set-align",
    align: "center",
  });
  const alignZip = await JSZip.loadAsync(Buffer.from(await afterAlignBlob.arrayBuffer()));
  const alignDoc = parser.parseFromString(await alignZip.file("word/document.xml").async("text"), "application/xml");
  const alignP2 = directChildren(alignDoc.getElementsByTagNameNS(W_NS, "body")[0], "p")[2];
  const alignPPr = directChild(alignP2, "pPr");
  assert.equal(attrW(directChild(alignPPr, "jc"), "val"), "center", "set-align writes jc='center'");
  const childTags = alignPPr.childNodes.filter((n) => n.nodeType === 1).map((n) => n.localName);
  const jcIdx = childTags.indexOf("jc");
  const indIdx = childTags.indexOf("ind");
  const olIdx = childTags.indexOf("outlineLvl");
  const rPrIdx = childTags.indexOf("rPr");
  assert.ok(jcIdx > indIdx && jcIdx < olIdx && olIdx < rPrIdx, `PPR_SEQUENCE order violated: ${JSON.stringify(childTags)}`);
  assert.ok(PPR_SEQUENCE.indexOf("jc") < PPR_SEQUENCE.indexOf("outlineLvl"));

  // 3. delete removes target paragraph cleanly without touching neighbors
  const afterDeleteBlob = await applySurgicalEdit(afterAlignBlob, {
    paragraphIndex: 1,
    action: "delete",
  });
  const metasAfterDelete = await inspectEditableParagraphs(afterDeleteBlob);
  assert.equal(metasAfterDelete.length, 7, "Deleting P1 leaves 7 paragraphs");
  assert.equal(metasAfterDelete[0].text, "  Baris Satu \nBaris Dua  ", "Neighbor P0 untouched");
  assert.equal(metasAfterDelete[1].text, "Paragraf untuk uji perataan schema order.", "P2 shifted cleanly to index 1");
  assert.equal(metasAfterDelete[1].align, "center", "Shifted P2 keeps updated alignment");

  // 4. Safety lock enforcement throws on edit or delete of oMath / sectPr / drawing / hyperlink / fldChar
  for (const lockedIdx of [2, 3, 4, 5, 6]) {
    await assert.rejects(
      () => applySurgicalEdit(afterDeleteBlob, { paragraphIndex: lockedIdx, action: "delete" }),
      /dilindungi/i,
      `Locked paragraph ${lockedIdx} delete must throw`
    );
    await assert.rejects(
      () =>
        applySurgicalEdit(afterDeleteBlob, {
          paragraphIndex: lockedIdx,
          action: "replace-text",
          text: "Override",
        }),
      /dilindungi/i,
      `Locked paragraph ${lockedIdx} replace-text must throw`
    );
    await assert.rejects(
      () =>
        applySurgicalEdit(afterDeleteBlob, {
          paragraphIndex: lockedIdx,
          action: "set-align",
          align: "right",
        }),
      /dilindungi/i,
      `Locked paragraph ${lockedIdx} set-align must throw`
    );
  }
}

async function verifyPreLaunchQualityChecks() {
  const DOCX_MIME =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const skripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");

  // 1. Placeholder detector + Citation cross-checker + set-role test document
  const z = new JSZip();
  z.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  z.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  z.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="Caption"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
  );
  z.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Penelitian tahun 2024 dan 2026 menunjukkan hasil baik (Tabel 2.1), persamaan (1) meningkat 5% pada tanggal (4 September 2026) menurut Laudon &amp; Laudon (2007) serta (Raharjo &amp; Putra, 2023; Sari et al., 2024).</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>[Sisipkan bagan arsitektur sistem di sini]</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Catatan: hapus panduan ini sebelum dikumpulkan.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Nama: XXNAMAXX, NPM: xxxxx, Tahun 202X, &lt;JUDUL_BAB&gt;, Teori A.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="2"/></w:numPr></w:pPr><w:r><w:t>1.1 Target Role Switch</w:t></w:r></w:p>` +
      `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>[Masukkan contoh tabel di sini]</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Raharjo, B., &amp; Putra, D. (2023). Sistem Web. Informatika.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Sommerville, I. (2021). Software Engineering. Pearson.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Laudon, K. C., &amp; Laudon, J. P. (2007). Management Information Systems. Prentice Hall.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>` +
      `</w:body></w:document>`
  );

  const testBlob = new Blob([await z.generateAsync({ type: "nodebuffer" })], {
    type: DOCX_MIME,
  });

  // Check detectTemplatePlaceholders
  const phs = await detectTemplatePlaceholders(testBlob);
  const phMatched = phs.map((f) => f.matchedText);
  assert.ok(phMatched.some((t) => /\[Sisipkan bagan/i.test(t)), `Expected bracket placeholder, got ${JSON.stringify(phMatched)}`);
  assert.ok(phs.some((f) => f.category === "template-note"), `Expected template-note, got ${JSON.stringify(phs)}`);
  assert.ok(phMatched.includes("XXNAMAXX"), `Expected XXNAMAXX dummy token, got ${JSON.stringify(phMatched)}`);
  assert.ok(phMatched.some((t) => /NPM:\s*xxxxx/i.test(t)), `Expected NPM dummy token, got ${JSON.stringify(phMatched)}`);
  assert.ok(phMatched.includes("202X"), `Expected 202X dummy token, got ${JSON.stringify(phMatched)}`);
  assert.ok(phMatched.includes("Teori A"), `Expected Teori A dummy token, got ${JSON.stringify(phMatched)}`);
  assert.ok(phMatched.includes("<JUDUL_BAB>"), `Expected <JUDUL_BAB>, got ${JSON.stringify(phMatched)}`);
  assert.ok(phs.some((f) => f.paragraphIndex === null && !f.deletable && /Masukkan contoh tabel/i.test(f.matchedText)), "1-row placeholder table must be detected");
  assert.equal(phMatched.some((t) => /\b2024\b|\b2026\b/.test(t)), false, "Valid years 2024/2026 must NEVER trigger placeholder detector");

  // Check auditCitationsAndBibliography
  const citAudit = await auditCitationsAndBibliography(testBlob);
  assert.equal(citAudit.hasBibliography, true);
  assert.equal(citAudit.totalBibliographyEntries, 3);
  assert.equal(citAudit.totalInTextCitations, 3, `Expected 3 real citations (ignoring Tabel 2.1, (1), 5%, date), got ${citAudit.totalInTextCitations}: ${JSON.stringify(citAudit)}`);
  assert.equal(citAudit.missingFromBibliography.length, 1);
  assert.equal(citAudit.missingFromBibliography[0].author, "Sari");
  assert.equal(citAudit.uncitedInText.length, 1);
  assert.equal(citAudit.uncitedInText[0].author, "Sommerville");
  assert.ok(citAudit.alphabeticalIssues.length >= 1, "Out-of-order Laudon after Sommerville/Raharjo must be caught");
  assert.ok(citAudit.alphabeticalIssues.some((a) => a.entrySnippet.includes("Laudon")));

  // Check applySurgicalEdit action: "set-role" (h2 -> h3 keeps numPr, h3 -> body clears Heading/numPr & valid PPR_SEQUENCE, -> caption sets center single)
  const roleH3Blob = await applySurgicalEdit(
    testBlob,
    { paragraphIndex: 5, action: "set-role", role: "h3" },
    skripsiRule
  );
  const h3Doc = parser.parseFromString(
    await (await JSZip.loadAsync(Buffer.from(await roleH3Blob.arrayBuffer()))).file("word/document.xml").async("text"),
    "application/xml"
  );
  const p5H3 = directChildren(h3Doc.getElementsByTagNameNS(W_NS, "body")[0], "p")[5];
  const p5H3PPr = directChild(p5H3, "pPr");
  assert.equal(attrW(directChild(p5H3PPr, "pStyle"), "val"), "Heading3");
  assert.ok(directChild(p5H3PPr, "numPr"), "h2 -> h3 must preserve existing <w:numPr>");

  const roleBodyBlob = await applySurgicalEdit(
    roleH3Blob,
    { paragraphIndex: 5, action: "set-role", role: "body" },
    skripsiRule
  );
  const bodyDoc = parser.parseFromString(
    await (await JSZip.loadAsync(Buffer.from(await roleBodyBlob.arrayBuffer()))).file("word/document.xml").async("text"),
    "application/xml"
  );
  const p5Body = directChildren(bodyDoc.getElementsByTagNameNS(W_NS, "body")[0], "p")[5];
  const p5BodyPPr = directChild(p5Body, "pPr");
  assert.equal(attrW(directChild(p5BodyPPr, "pStyle"), "val"), "Normal");
  assert.equal(attrW(directChild(p5BodyPPr, "jc"), "val"), "both");
  assert.equal(directChild(p5BodyPPr, "numPr"), null, "heading -> body clears heading <w:numPr>");
  assert.equal(directChild(p5BodyPPr, "outlineLvl"), null, "heading -> body clears <w:outlineLvl>");
  const p5BodyTags = p5BodyPPr.childNodes.filter((n) => n.nodeType === 1).map((n) => n.localName);
  for (let i = 1; i < p5BodyTags.length; i++) {
    assert.ok(
      PPR_SEQUENCE.indexOf(p5BodyTags[i - 1]) <= PPR_SEQUENCE.indexOf(p5BodyTags[i]),
      `set-role body violated PPR_SEQUENCE: ${JSON.stringify(p5BodyTags)}`
    );
  }

  const roleCapBlob = await applySurgicalEdit(
    roleBodyBlob,
    { paragraphIndex: 5, action: "set-role", role: "caption" },
    skripsiRule
  );
  const capDoc = parser.parseFromString(
    await (await JSZip.loadAsync(Buffer.from(await roleCapBlob.arrayBuffer()))).file("word/document.xml").async("text"),
    "application/xml"
  );
  const p5CapPPr = directChild(directChildren(capDoc.getElementsByTagNameNS(W_NS, "body")[0], "p")[5], "pPr");
  assert.equal(attrW(directChild(p5CapPPr, "jc"), "val"), "center");
  assert.equal(attrW(directChild(p5CapPPr, "spacing"), "line"), "240");

  // Lock enforcement on set-role for <w:sectPr> paragraph (index 10)
  await assert.rejects(
    () => applySurgicalEdit(testBlob, { paragraphIndex: 10, action: "set-role", role: "body" }, skripsiRule),
    /dilindungi/i,
    "Locked paragraph set-role must throw"
  );

  // Check generateSampleMessyReportFile end-to-end
  const demoFile = await generateSampleMessyReportFile();
  assert.equal(demoFile.name, "Contoh_Laporan_Berantakan.docx");
  const demoAudit = await auditDocx(demoFile, skripsiRule);
  assert.ok(demoAudit.score < 85, `Sample messy report should fail format audit (<85%), got ${demoAudit.score}%`);
  const demoPh = await detectTemplatePlaceholders(demoFile);
  assert.ok(demoPh.length >= 3, `Sample report expected >= 3 placeholder findings, got ${demoPh.length}`);
  const demoCit = await auditCitationsAndBibliography(demoFile);
  assert.equal(demoCit.missingFromBibliography.length, 1, "Sample report must have 1 missing citation (Pressman & Maxim, 2020)");
  assert.equal(demoCit.uncitedInText.length, 1, "Sample report must have 1 uncited entry (Sommerville, 2021)");
  assert.ok(demoCit.alphabeticalIssues.length >= 1, "Sample report must demonstrate A-Z bibliography issue");

  const fixedDemoBlob = await autoFixDocx(demoFile, skripsiRule);
  const fixedDemoFile = new File([Buffer.from(await fixedDemoBlob.arrayBuffer())], "demo_rapi.docx", {
    type: DOCX_MIME,
  });
  const fixedDemoAudit = await auditDocx(fixedDemoFile, skripsiRule);
  assert.ok(fixedDemoAudit.score >= 85, `Auto-fixed demo report should pass >= 85%, got ${fixedDemoAudit.score}%`);
}

async function main() {
  const synthMeidaBuf = await createSyntheticMeidaDocx(JSZip);
  const synthPaperBuf = await createSyntheticPaperDocx(JSZip);
  const customNumberedBuf = await createSyntheticCustomNumberedHeadingDocx(JSZip);

  const outDir = path.join(PROJECT_ROOT, "tests/.out");
  fs.mkdirSync(outDir, { recursive: true });

  console.log("1. Testing synthetic full thesis/magang fixture (Meida structure)...");
  const synthFixed = await verifyReportAssertions(synthMeidaBuf, "synthetic-meida");
  fs.writeFileSync(path.join(outDir, "synthetic_meida_skripsi4433.docx"), synthFixed);

  const realCandidates = [
    path.join(PROJECT_ROOT, "tests/fixtures/Laporan_Magang_Meida_Santika_Putriasmi_211629313.docx"),
    path.join(REPO_ROOT, "tests/fixtures/Laporan_Magang_Meida_Santika_Putriasmi_211629313.docx"),
    path.join(REPO_ROOT, "test/fixtures/Laporan_Magang_Meida_Santika_Putriasmi_211629313.docx"),
  ];
  const realPath = realCandidates.find((p) => fs.existsSync(p));
  if (realPath) {
    console.log(`2. Testing real fixture: ${path.basename(realPath)}...`);
    const realFixed = await verifyReportAssertions(fs.readFileSync(realPath), "real-meida");
    fs.writeFileSync(path.join(outDir, "real_meida_skripsi4433.docx"), realFixed);
  } else {
    console.log("2. Real unformatted Meida fixture not found inside repo; synthetic identical fixture verified.");
  }

  console.log("3. Testing all 14 official presets XML execution matrix...");
  const all14 = await verifyAll14Presets(synthPaperBuf, synthMeidaBuf);
  for (const id of ["ieee-a4", "apa-standar", "chicago-turabian"]) {
    fs.writeFileSync(path.join(outDir, `${id}_sample.docx`), all14.get(id));
  }

  const apaCandidates = [
    path.join(PROJECT_ROOT, "tests/fixtures/professional-paper.docx"),
    path.join(REPO_ROOT, "tests/fixtures/professional-paper.docx"),
    path.join(REPO_ROOT, "test/fixtures/professional-paper.docx"),
  ];
  const apaPath = apaCandidates.find((p) => fs.existsSync(p));
  const apaBuf = apaPath ? fs.readFileSync(apaPath) : null;
  if (apaBuf) {
    console.log(`4. Testing APA 7th gold-standard fixture: ${path.basename(apaPath)}...`);
    const apaFixed = await verifyApaGoldStandard(apaBuf, "apa-gold");
    fs.writeFileSync(path.join(outDir, "apa_gold_standard_rapi.docx"), apaFixed);

    console.log("4b. Testing APA 7th via Ikuti Template (extractRuleFromTemplate)...");
    const apaExtracted = await extractRuleFromTemplate(
      new File([apaBuf], "professional-paper-template.docx", {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }),
      { autoCorrectStructure: true }
    );
    assert.equal(apaExtracted.rule.captionStyle, "apa", "APA template extraction must detect captionStyle='apa'");
    assert.equal(apaExtracted.rule.abstractNoIndent, true, "APA template extraction must detect abstractNoIndent=true");
    assert.equal(apaExtracted.rule.headings.h3Italic, true, "APA template extraction must detect h3Italic=true");
    assert.equal(apaExtracted.rule.table?.borderStyle, "apa-horizontal", "APA template extraction must detect apa-horizontal borderStyle");
    assertCleanCorrections(apaExtracted.corrections, "apa-extracted-template");
    const apaExtractedFixed = await verifyApaGoldStandard(apaBuf, "apa-extracted-template", apaExtracted.rule);
    fs.writeFileSync(path.join(outDir, "apa_extracted_template_rapi.docx"), apaExtractedFixed);
  } else {
    console.log("4. APA 7th gold-standard fixture not found; skipped.");
  }

  const tplCandidates = [
    path.join(PROJECT_ROOT, "tests/fixtures/Template Laporan Akhir UAS Algorithms 1 (1).docx"),
    path.join(REPO_ROOT, "tests/fixtures/Template Laporan Akhir UAS Algorithms 1 (1).docx"),
    path.join(REPO_ROOT, "test/fixtures/Template Laporan Akhir UAS Algorithms 1 (1).docx"),
  ];
  const uasRepCandidates = [
    path.join(PROJECT_ROOT, "tests/fixtures/UAS_OOP_KelompokXX_Laporan (2)_rapi.docx"),
    path.join(REPO_ROOT, "tests/fixtures/UAS_OOP_KelompokXX_Laporan (2)_rapi.docx"),
    path.join(REPO_ROOT, "test/fixtures/UAS_OOP_KelompokXX_Laporan (2)_rapi.docx"),
  ];
  const tplPath = tplCandidates.find((p) => fs.existsSync(p));
  const uasRepPath = uasRepCandidates.find((p) => fs.existsSync(p));
  if (tplPath) {
    console.log(`5. Testing template extraction & UAS report consistency: ${path.basename(tplPath)}...`);
    const uasOut = await verifyTemplateUasExtractionAndFix(
      fs.readFileSync(tplPath),
      uasRepPath ? fs.readFileSync(uasRepPath) : null,
      "uas-template"
    );
    fs.writeFileSync(path.join(outDir, "uas_oop_template_rapi.docx"), uasOut);
  } else {
    console.log("5. UAS template fixture not found; skipped.");
  }

  console.log("6. Verifying 2x-pass idempotency & zero orphan parts (Kampus, APA, 2-col IEEE)...");
  await verifyIdempotencyAndZeroOrphans(
    synthMeidaBuf,
    FORMAT_PRESETS.find((r) => r.id === "skripsi-4433"),
    "idemp-kampus"
  );
  await verifyIdempotencyAndZeroOrphans(
    apaBuf ?? synthPaperBuf,
    FORMAT_PRESETS.find((r) => r.id === "apa-standar"),
    "idemp-apa"
  );
  await verifyIdempotencyAndZeroOrphans(
    synthPaperBuf,
    FORMAT_PRESETS.find((r) => r.id === "ieee-a4"),
    "idemp-ieee-2col"
  );

  console.log("7. Verifying split APA feature isolation & meta-zone/lineRule='exact' extraction...");
  await verifySplitFeatureIsolationAndMetaFilter(synthMeidaBuf);

  console.log("8. Verifying PTA template Mode Murni (OFF) vs Auto-Correct (ON), oMath, Cover hidden anchor & Heading numPr...");
  await verifyPtaTemplateAndModes();

  console.log("9. Verifying KP template typography extraction and Strict Mode normalization...");
  await verifyKpStrictTypography();

  console.log("10. Verifying custom-numbered Heading 3 detection and body indentation in both modes...");
  await verifyCustomNumberedHeadingIndent(customNumberedBuf);

  console.log("11. Verifying foreign word/phrase/sentence detector & safe OOXML italicizer...");
  await verifyForeignTermDetectorAndItalicizer(synthPaperBuf);

  console.log("12. Verifying OOXML-safe surgical editor (replace-text, delete, set-align & safety locks)...");
  await verifySurgicalEditor();

  console.log("13. Verifying pre-launch quality checks (placeholders, citations, set-role & demo generator)...");
  await verifyPreLaunchQualityChecks();

  console.log("14. Verifying Hybrid Mode AI Pintar (API guardrails, homonym/KBBI/proper-noun/citation safety & Strict Mode isolation)...");
  await verifyHybridAiMode();

  console.log("15. Verifying 5-page pagination synchronization (DOCX settings/pgNumType <-> Preview/PDF & TOC tabs)...");
  await verifyPaginationSynchronization();

  console.log("16. Verifying Template Style Inheritance & Identity Preservation (styles.xml -> extracted rule -> Mode Standar & Mode AI)...");
  await verifyTemplateIdentityAndPreservation();

  console.log("17. Verifying 2-Pass AI Pipeline, 503-to-Lite Fallback, Post-AI Verifier & Editorial Warnings...");
  await verifyTwoPassAiAndVerifier();

  console.log("18. Verifying Universal Multi-Document Archetypes, Language Awareness, TextPatches, sectPr Delete Migration & Self-Healing XML Verifier...");
  await verifyUniversalArchetypesAndSelfHealing();

  console.log("ALL OOXML REGRESSION ASSERTIONS PASSED (14/14 presets + full Meida + APA 7th gold/template + UAS template + 2x idempotency + split flags + PTA modes + KP strict typography + custom-numbered H3 indentation + foreign term italicizer + surgical editor + pre-launch quality pack + hybrid AI mode + pagination sync + template identity + 2-pass AI pipeline + 4 universal archetypes).");
}

async function verifyHybridAiMode() {
  const prevApiKey = process.env.GEMINI_API_KEY;
  const prevApiKeys = process.env.GEMINI_API_KEYS;
  const prevModel = process.env.GEMINI_MODEL;
  const prevTier = process.env.GEMINI_API_TIER;
  const prevStructuralModel = process.env.GEMINI_STRUCTURAL_MODEL;
  const prevBatchModel = process.env.GEMINI_BATCH_MODEL;
  const origFetch = globalThis.fetch;

  try {
    modelCooldownUntil.clear();
    delete process.env.GEMINI_API_TIER;
    delete process.env.GEMINI_STRUCTURAL_MODEL;
    delete process.env.GEMINI_BATCH_MODEL;
    delete process.env.GEMINI_MODEL;
    assert.equal(maxDuration, 60, "route.ts must export maxDuration = 60");

    // A. Route Handler: 503 when GEMINI_API_KEY / GEMINI_API_KEYS missing + clear diagnostic reason
    delete process.env.GEMINI_API_KEY;
    delete process.env.GEMINI_API_KEYS;
    const req503 = new Request("http://localhost/api/ai-analyze", {
      method: "POST",
      headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.1" },
      body: JSON.stringify({
        paragraphs: [{ index: 0, text: "Penelitian metode in vitro.", localRole: "body" }],
      }),
    });
    const res503 = await aiAnalyzePost(req503);
    assert.equal(res503.status, 503, `Expected 503 without GEMINI_API_KEY, got ${res503.status}`);
    const body503 = await res503.json();
    assert.equal(body503.error, "AI_NOT_CONFIGURED");
    assert.equal(body503.reason, "API key belum diset di server");

    // Local Mode blind regex check: words with double consonants or -ing/-al MUST NEVER italicize
    assert.deepEqual(
      findForeignSpans(
        "Pada tanggal 10 Januari, Motto kami adalah membantu Pendamping dan pelanggan dengan anggaran tunggal secara massal maupun daring saling terhubung."
      ),
      [],
      "Indonesian words (tanggal, Motto, Pendamping, pelanggan, anggaran, tunggal, massal, daring, saling) must yield 0 foreign spans in Local Mode"
    );

    // B. Route Handler: 400 on oversized paragraph count (> 60) and oversized serialized body (> 30,000 chars)
    process.env.GEMINI_API_KEY = "dummy-test-key";
    const tooMany = Array.from({ length: 61 }, (_, idx) => ({
      index: idx,
      text: "Paragraf uji.",
      localRole: "body",
    }));
    const res400Count = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.2" },
        body: JSON.stringify({ paragraphs: tooMany }),
      })
    );
    assert.equal(res400Count.status, 400, `Expected 400 for 61 paragraphs, got ${res400Count.status}`);

    const tooLongTotal = Array.from({ length: 24 }, (_, idx) => ({
      index: idx,
      text: "A".repeat(1400),
      localRole: "body",
    }));
    const res400Chars = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.3" },
        body: JSON.stringify({ paragraphs: tooLongTotal }),
      })
    );
    assert.equal(res400Chars.status, 400, `Expected 400 for >30,000 serialized chars, got ${res400Chars.status}`);

    // C. Route Handler: Free tier default chain (gemini-3.7-flash -> gemini-3.5-flash-lite),
    // GEMINI_STRUCTURAL_MODEL / GEMINI_BATCH_MODEL overrides, temperature: 0, maxOutputTokens: 8192
    delete process.env.GEMINI_MODEL;
    delete process.env.GEMINI_API_TIER;
    delete process.env.GEMINI_STRUCTURAL_MODEL;
    delete process.env.GEMINI_BATCH_MODEL;
    let capturedGeminiUrls = [];
    let capturedConfigs = [];
    globalThis.fetch = async (url, init) => {
      capturedGeminiUrls.push(String(url));
      const parsedBody = JSON.parse(String(init?.body ?? "{}"));
      capturedConfigs.push({ headers: init?.headers, generationConfig: parsedBody.generationConfig });
      const upstreamPayload = {
        candidates: [
          {
            content: {
              parts: [
                {
                  thought: true,
                  text: "Thinking process should be skipped completely.",
                },
                {
                  text: JSON.stringify({
                    documentLanguage: "id",
                    detectedProperNouns: ["PT Nusantara Smart Logistics"],
                    bab1StartIndex: 2,
                    // Sparse decisions: heading lacks italicTerms[], ordinary body omitted safely
                    paragraphDecisions: [
                      {
                        index: 2,
                        role: "heading1",
                        pageBreakBefore: true,
                        alignment: "center",
                        numberingFix: "BAB II TINJAUAN PUSTAKA",
                      },
                      {
                        index: 3,
                        role: "body",
                        italicTerms: ["in vitro", "accrual basis", "actus reus"],
                        excludeTerms: ["modal"],
                      },
                      {
                        index: 999, // invalid index must be stripped
                        italicTerms: ["hallucinated"],
                      },
                    ],
                    editorialWarnings: [
                      {
                        index: 3,
                        category: "typo",
                        snippet: "metodee",
                        issue: "Salah ketik kata 'metodee'",
                        suggestion: "metode",
                      },
                    ],
                  }),
                },
              ],
            },
          },
        ],
      };
      return new Response(JSON.stringify(upstreamPayload), {
        status: 200,
        headers: { "Content-Type": "application/json" },
      });
    };

    const res200 = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.4" },
        body: JSON.stringify({
          paragraphs: [
            { index: 2, text: "BAB IITINJAUAN PUSTAKA", localRole: "body", isBold: true },
            { index: 3, text: "Penelitian memakai metodee in vitro dan accrual basis.", localRole: "body" },
          ],
        }),
      })
    );
    assert.equal(res200.status, 200, `Expected 200 from /api/ai-analyze, got ${res200.status}`);
    assert.ok(
      capturedGeminiUrls[0].includes("gemini-3.5-flash-lite:generateContent"),
      `Expected free tier default pass2 model gemini-3.5-flash-lite when env overrides unset, got ${capturedGeminiUrls[0]}`
    );
    assert.equal(capturedConfigs[0]?.headers?.["x-goog-api-key"], "dummy-test-key");
    assert.equal(capturedConfigs[0]?.generationConfig?.thinkingConfig, undefined, "pass2-audit on gemini-3.5-flash-lite must omit thinkingConfig");
    assert.equal(capturedConfigs[0]?.generationConfig?.temperature, 0, "generationConfig must use temperature: 0");
    assert.equal(capturedConfigs[0]?.generationConfig?.maxOutputTokens, 8192, "generationConfig must set maxOutputTokens: 8192");

    const json200 = await res200.json();
    assert.equal(json200.tier, "free");
    assert.equal(json200.modelUsed, "gemini-3.5-flash-lite");
    assert.equal(json200.winningModel, "gemini-3.5-flash-lite");
    assert.equal(json200.batchesCompleted, 1);
    assert.equal(json200.batchesTotal, 1);
    assert.equal(json200.fallbackOccurred, false);
    assert.equal(json200.bab1StartIndex, 2);
    assert.deepEqual(json200.detectedProperNouns, ["PT Nusantara Smart Logistics"]);
    assert.equal(json200.paragraphDecisions.length, 2);
    assert.equal(json200.paragraphDecisions[0].numberingFix, "BAB II TINJAUAN PUSTAKA");
    assert.equal(json200.editorialWarnings?.length, 1);

    // Hybrid 2-Model Routing: GEMINI_STRUCTURAL_MODEL=gemini-3.7-flash + GEMINI_BATCH_MODEL=gemini-3.5-flash-lite
    // Pass 2 goes directly to gemini-3.5-flash-lite; explicit preferredModel=gemini-3.8-flash falls back 3.8 -> 3.7 -> 3.5-flash-lite on 503.
    modelCooldownUntil.clear();
    process.env.GEMINI_STRUCTURAL_MODEL = "gemini-3.7-flash";
    process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";
    capturedGeminiUrls = [];
    capturedConfigs = [];
    globalThis.fetch = async (url, init) => {
      const urlStr = String(url);
      capturedGeminiUrls.push(urlStr);
      capturedConfigs.push(JSON.parse(String(init?.body ?? "{}")).generationConfig);
      if (urlStr.includes("gemini-3.8-flash") || urlStr.includes("gemini-3.7-flash")) {
        return new Response(
          JSON.stringify({ error: { status: "UNAVAILABLE", message: "Model overloaded" } }),
          { status: 503 }
        );
      }
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      documentLanguage: "id",
                      detectedProperNouns: [],
                      bab1StartIndex: null,
                      paragraphDecisions: [
                        { index: 2, role: "body", italicTerms: ["in vitro"] },
                      ],
                      editorialWarnings: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };

    const resDirectPass2Lite = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.5" },
        body: JSON.stringify({
          mode: "pass2-audit",
          paragraphs: [{ index: 2, text: "Uji metode in vitro.", localRole: "body" }],
        }),
      })
    );
    assert.equal(resDirectPass2Lite.status, 200);
    assert.equal(capturedGeminiUrls.length, 1, "Pass 2 with GEMINI_BATCH_MODEL=gemini-3.5-flash-lite must go straight to gemini-3.5-flash-lite");
    assert.ok(capturedGeminiUrls[0].includes("gemini-3.5-flash-lite"));
    assert.equal(capturedConfigs[0]?.thinkingConfig, undefined);
    const jsonDirectPass2Lite = await resDirectPass2Lite.json();
    assert.equal(jsonDirectPass2Lite.modelUsed, "gemini-3.5-flash-lite");
    assert.equal(jsonDirectPass2Lite.fallbackOccurred, false);

    // Explicit preferredModel=gemini-3.8-flash uses LOW thinking and falls back across 3.8 -> 3.7 -> 3.5-flash-lite on 503
    delete process.env.GEMINI_STRUCTURAL_MODEL;
    delete process.env.GEMINI_BATCH_MODEL;
    capturedGeminiUrls = [];
    capturedConfigs = [];
    const resFallback200 = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.5" },
        body: JSON.stringify({
          mode: "pass2-audit",
          preferredModel: "gemini-3.8-flash",
          paragraphs: [{ index: 2, text: "Uji metode in vitro.", localRole: "body" }],
        }),
      })
    );
    assert.equal(resFallback200.status, 200, "Immediate 503->lite fallback must return 200");
    assert.equal(
      capturedGeminiUrls.length,
      2,
      `Expected 2 attempts (3.8 -> 3.5-flash-lite), got ${capturedGeminiUrls.length}`
    );
    assert.ok(capturedGeminiUrls[0].includes("gemini-3.8-flash"));
    assert.ok(capturedGeminiUrls[1].includes("gemini-3.5-flash-lite"));
    assert.equal(capturedConfigs[0]?.thinkingConfig?.thinkingLevel, "MINIMAL", "pass2-audit on 3.8-flash must use MINIMAL thinking");
    assert.equal(capturedConfigs[0]?.temperature, 0);
    assert.equal(capturedConfigs[0]?.maxOutputTokens, 8192);
    assert.equal(capturedConfigs[1]?.thinkingConfig, undefined, "gemini-3.5-flash-lite fallback MUST omit thinkingConfig");
    assert.equal(capturedConfigs[1]?.temperature, 0);
    assert.equal(capturedConfigs[1]?.maxOutputTokens, 8192);
    const jsonFallback200 = await resFallback200.json();
    assert.equal(jsonFallback200.requestedModel, "gemini-3.8-flash");
    assert.equal(jsonFallback200.modelUsed, "gemini-3.5-flash-lite");
    assert.equal(jsonFallback200.winningModel, "gemini-3.5-flash-lite");
    assert.equal(jsonFallback200.fallbackOccurred, true);
    assert.ok(
      jsonFallback200.fallbackReason?.includes("gemini-3.8-flash: 503 (padat)"),
      `Expected concise 503 fallbackReason, got ${jsonFallback200.fallbackReason}`
    );
    modelCooldownUntil.clear();

    // Model-wide HTTP 503: immediately fail over from overloaded model #1 to healthy fallback model #2 without stalling,
    // and persistent 503 across all models preserves HTTP 503 status with distinct per-model diagnostics
    process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";
    let lite503Calls = [];
    const lite503Start = Date.now();
    globalThis.fetch = async (url) => {
      const u = String(url);
      lite503Calls.push(u);
      if (u.includes("gemini-3.5-flash-lite")) {
        return new Response(
          JSON.stringify({
            error: {
              status: "UNAVAILABLE",
              message: "Service temporarily overloaded. See https://ai.google.dev/gemini-api/docs/rate-limits for details.",
            },
          }),
          { status: 503 }
        );
      }
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      documentLanguage: "id",
                      detectedProperNouns: [],
                      bab1StartIndex: null,
                      paragraphDecisions: [{ index: 2, role: "body", italicTerms: ["in vitro"] }],
                      editorialWarnings: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    const resLite503Immediate = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.15" },
        body: JSON.stringify({
          mode: "pass2-audit",
          paragraphs: [{ index: 2, text: "Uji metode in vitro.", localRole: "body" }],
        }),
      })
    );
    assert.equal(resLite503Immediate.status, 200);
    assert.equal(lite503Calls.length, 2, `503 on overloaded primary must fail over immediately (2 calls), got ${JSON.stringify(lite503Calls)}`);
    assert.ok(lite503Calls[0].includes("gemini-3.5-flash-lite"));
    assert.ok(lite503Calls[1].includes("gemini-3.7-flash"));
    assert.ok(Date.now() - lite503Start < 500, "503 model failover must not stall waiting on retries");
    assert.ok((modelCooldownUntil.get("gemini-3.5-flash-lite") ?? 0) > Date.now(), "503 model must enter temporary overload cooldown");

    modelCooldownUntil.clear();
    globalThis.fetch = async () =>
      new Response(
        JSON.stringify({
          error: { status: "UNAVAILABLE", message: "High demand spike across models." },
        }),
        { status: 503 }
      );
    const resAll503Status = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.15c" },
        body: JSON.stringify({
          mode: "pass2-audit",
          paragraphs: [{ index: 2, text: "Uji status 503 penuh.", localRole: "body" }],
        }),
      })
    );
    assert.equal(resAll503Status.status, 503, `Upstream 503 exhaustion must preserve HTTP 503 instead of 502; got ${resAll503Status.status}`);
    const jsonAll503 = await resAll503Status.json();
    assert.ok(
      jsonAll503.reason.includes("gemini-3.5-flash-lite: 503 (padat)") &&
        jsonAll503.reason.includes("gemini-3.7-flash: 503 (padat)"),
      `Expected concise multi-model 503 summary, got ${jsonAll503.reason}`
    );
    modelCooldownUntil.clear();

    // 429 Quota short-circuit: NEVER retry 429 twice on same model in one loop, record in exhaustedModels, skip across requests, format concise reason without URL dumps
    let quota429Urls = [];
    // 1. Single retry on HTTP 429 for gemini-3.5-flash-lite using retryDelay/Retry-After -> recovers cleanly without exhausting
    let liteRetryCalls = 0;
    globalThis.fetch = async (url) => {
      const u = String(url);
      quota429Urls.push(u);
      if (u.includes("gemini-3.5-flash-lite")) {
        liteRetryCalls++;
        if (liteRetryCalls === 1) {
          return new Response(
            JSON.stringify({
              error: {
                status: "RESOURCE_EXHAUSTED",
                message: "Quota exceeded. Please retry in 600ms.",
                details: [{ "@type": "type.googleapis.com/google.rpc.RetryInfo", retryDelay: "600ms" }],
              },
            }),
            { status: 429 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        bab1StartIndex: null,
                        paragraphDecisions: [{ index: 2, role: "body", italicTerms: [] }],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      }
      throw new Error(`Unexpected fallback url ${u}`);
    };
    const res429LiteRecover = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.17" },
        body: JSON.stringify({
          mode: "pass2-audit",
          paragraphs: [{ index: 2, text: "Uji retryDelay 429.", localRole: "body" }],
        }),
      })
    );
    assert.equal(res429LiteRecover.status, 200);
    assert.equal(liteRetryCalls, 2, "gemini-3.5-flash-lite must retry 429 ONCE after retryDelay");
    const jsonLiteRecover = await res429LiteRecover.json();
    assert.equal(jsonLiteRecover.modelUsed, "gemini-3.5-flash-lite");
    assert.equal(jsonLiteRecover.fallbackOccurred, false);
    assert.deepEqual(jsonLiteRecover.exhaustedModels, []);

    // 2. Repeated 429 on gemini-3.5-flash-lite: retry ONCE then mark exhausted and fall back; non-lite 429 NEVER retries twice
    quota429Urls = [];
    globalThis.fetch = async (url) => {
      const u = String(url);
      quota429Urls.push(u);
      if (u.includes("gemini-3.5-flash-lite")) {
        return new Response(
          JSON.stringify({
            error: {
              status: "RESOURCE_EXHAUSTED",
              message: "Quota exceeded for quota metric 'Generate Content API requests'. Visit https://ai.google.dev/gemini-api/docs/rate-limits",
              details: [{ retryDelay: "500ms" }],
            },
          }),
          { status: 429 }
        );
      }
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      documentLanguage: "id",
                      detectedProperNouns: [],
                      bab1StartIndex: null,
                      paragraphDecisions: [{ index: 2, role: "body", italicTerms: [] }],
                      editorialWarnings: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    const res429Fallback = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.18" },
        body: JSON.stringify({
          mode: "pass2-audit",
          paragraphs: [{ index: 2, text: "Uji kuota.", localRole: "body" }],
        }),
      })
    );
    assert.equal(res429Fallback.status, 200);
    assert.equal(
      quota429Urls.filter((u) => u.includes("gemini-3.5-flash-lite")).length,
      2,
      `gemini-3.5-flash-lite must retry 429 ONCE before falling back (total 2 calls); got ${JSON.stringify(quota429Urls)}`
    );
    const json429Fallback = await res429Fallback.json();
    assert.equal(json429Fallback.fallbackReason, "gemini-3.5-flash-lite: 429 (kuota)");
    assert.equal(json429Fallback.fallbackReason.includes("https://"), false);
    assert.ok(json429Fallback.exhaustedModels?.includes("gemini-3.5-flash-lite"));

    // Non-lite models (gemini-3.7-flash) MUST NEVER retry 429 twice even with Retry-After header
    process.env.GEMINI_STRUCTURAL_MODEL = "gemini-3.7-flash";
    delete process.env.GEMINI_BATCH_MODEL;
    const nonLite429Urls = [];
    globalThis.fetch = async (url) => {
      const u = String(url);
      nonLite429Urls.push(u);
      if (u.includes("gemini-3.7-flash")) {
        return new Response(
          JSON.stringify({ error: { status: "RESOURCE_EXHAUSTED", message: "429 on 3.7-flash" } }),
          { status: 429, headers: { "Retry-After": "1" } }
        );
      }
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      documentLanguage: "id",
                      coverRange: null,
                      frontMatterRange: null,
                      tocRange: null,
                      bab1StartIndex: null,
                      bibliographyHeadingIndex: null,
                      appendixHeadingIndex: null,
                      chapterIndices: [],
                      detectedProperNouns: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    const resNonLite429 = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.19" },
        body: JSON.stringify({
          mode: "pass1-map",
          paragraphs: [{ index: 0, text: "BAB I PENDAHULUAN", localRole: "heading1" }],
        }),
      })
    );
    delete process.env.GEMINI_STRUCTURAL_MODEL;
    assert.equal(resNonLite429.status, 200);
    assert.equal(
      nonLite429Urls.filter((u) => u.includes("gemini-3.7-flash")).length,
      1,
      `Non-lite model 429 must NEVER retry twice; got ${JSON.stringify(nonLite429Urls)}`
    );

    // Subsequent batch passing exhaustedModels MUST skip gemini-3.5-flash-lite immediately without hitting 429 again
    process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";
    quota429Urls = [];
    globalThis.fetch = async (url) => {
      const u = String(url);
      quota429Urls.push(u);
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      documentLanguage: "id",
                      detectedProperNouns: [],
                      bab1StartIndex: null,
                      paragraphDecisions: [{ index: 2, role: "body", italicTerms: [] }],
                      editorialWarnings: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    const resShortCircuitNextBatch = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.20" },
        body: JSON.stringify({
          mode: "pass2-audit",
          exhaustedModels: json429Fallback.exhaustedModels,
          paragraphs: [{ index: 2, text: "Batch berikutnya.", localRole: "body" }],
        }),
      })
    );
    assert.equal(resShortCircuitNextBatch.status, 200);
    assert.equal(
      quota429Urls.some((u) => u.includes("gemini-3.5-flash-lite")),
      false,
      `Subsequent batch must skip exhausted gemini-3.5-flash-lite immediately; got ${JSON.stringify(quota429Urls)}`
    );

    // Invalid GEMINI_BATCH_MODEL defaults cleanly to gemini-3.5-flash-lite; Pass 1 with GEMINI_STRUCTURAL_MODEL=gemini-3.7-flash + HTTP 400 /thinking/i falls back thinkingBudget: 512 -> thinkingLevel: LOW -> omit
    process.env.GEMINI_BATCH_MODEL = "not a valid model!";
    delete process.env.GEMINI_STRUCTURAL_MODEL;
    capturedGeminiUrls = [];
    capturedConfigs = [];
    globalThis.fetch = async (url, init) => {
      capturedGeminiUrls.push(String(url));
      capturedConfigs.push(JSON.parse(String(init?.body ?? "{}")).generationConfig);
      return new Response(
        JSON.stringify({
          candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: null, paragraphDecisions: [], editorialWarnings: [] }) }] } }],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    const resLiteDefault = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.6" },
        body: JSON.stringify({
          paragraphs: [{ index: 2, text: "Uji metode in vitro.", localRole: "body" }],
        }),
      })
    );
    assert.equal(resLiteDefault.status, 200);
    assert.ok(capturedGeminiUrls[0].includes("gemini-3.5-flash-lite"));
    assert.equal(capturedConfigs[0]?.temperature, 0);
    assert.equal(capturedConfigs[0]?.thinkingConfig, undefined);

    delete process.env.GEMINI_BATCH_MODEL;
    process.env.GEMINI_STRUCTURAL_MODEL = "gemini-3.7-flash";
    let thinking400Urls = [];
    let thinking400Configs = [];
    globalThis.fetch = async (url, init) => {
      thinking400Urls.push(String(url));
      const genCfg = JSON.parse(String(init?.body ?? "{}")).generationConfig;
      thinking400Configs.push(genCfg);
      if (genCfg?.thinkingConfig) {
        return new Response(
          JSON.stringify({
            error: {
              status: "INVALID_ARGUMENT",
              message: "Thinking budget/level not supported for this preview variant",
            },
          }),
          { status: 400 }
        );
      }
      return new Response(
        JSON.stringify({
          candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", coverRange: null, frontMatterRange: null, tocRange: null, bab1StartIndex: null, bibliographyHeadingIndex: null, appendixHeadingIndex: null, chapterIndices: [], detectedProperNouns: [] }) }] } }],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    const resThinking400Healed = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.16" },
        body: JSON.stringify({
          mode: "pass1-map",
          outline: [{ index: 2, text: "BAB I PENDAHULUAN", localRole: "h1" }],
        }),
      })
    );
    assert.equal(resThinking400Healed.status, 200, "HTTP 400 matching /thinking/i must auto-retry same model cleanly");
    assert.equal(thinking400Urls.length, 3);
    assert.ok(thinking400Urls.every((u) => u.includes("gemini-3.7-flash")));
    assert.equal(thinking400Configs[0]?.thinkingConfig?.thinkingBudget, 512);
    assert.equal(thinking400Configs[1]?.thinkingConfig?.thinkingLevel, "LOW");
    assert.equal(thinking400Configs[2]?.thinkingConfig, undefined);
    const jsonThinkingHealed = await resThinking400Healed.json();
    assert.equal(jsonThinkingHealed.modelUsed, "gemini-3.7-flash");
    assert.equal(jsonThinkingHealed.fallbackOccurred, false);

    // HTTP 400 non-thinking error must preserve exact Gemini error.message per model without masking
    delete process.env.GEMINI_MODEL;
    delete process.env.GEMINI_STRUCTURAL_MODEL;
    delete process.env.GEMINI_BATCH_MODEL;
    globalThis.fetch = async () =>
      new Response(
        JSON.stringify({
          error: {
            status: "INVALID_ARGUMENT",
            message: "Invalid JSON payload schema violation at field X",
          },
        }),
        { status: 400 }
      );
    const res400Diag = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.17" },
        body: JSON.stringify({ paragraphs: [{ index: 0, text: "Uji.", localRole: "body" }] }),
      })
    );
    assert.equal(res400Diag.status, 502);
    const json400Diag = await res400Diag.json();
    assert.ok(
      json400Diag.reason.includes("gemini-3.7-flash: 400 (Invalid JSON payload schema violation at field X)") &&
        json400Diag.reason.includes("gemini-3.5-flash-lite: 400 (Invalid JSON payload schema violation at field X)"),
      `Expected full multi-model HTTP 400 diagnostics, got ${json400Diag.reason}`
    );

    // Full chain failure (404, 429, TimeoutError) surfaces concise per-model diagnostics & batchesCompleted=0
    globalThis.fetch = async () => new Response(JSON.stringify({ error: { status: "NOT_FOUND" } }), { status: 404 });
    const res404 = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.7" },
        body: JSON.stringify({ paragraphs: [{ index: 0, text: "Uji.", localRole: "body" }] }),
      })
    );
    assert.equal(res404.status, 502);
    const json404 = await res404.json();
    assert.ok(
      json404.reason.includes("gemini-3.7-flash: 404 (tidak ada)") &&
        json404.reason.includes("gemini-3.5-flash-lite: 404 (tidak ada)"),
      `Expected per-model 404 reason, got ${json404.reason}`
    );
    assert.equal(json404.batchesCompleted, 0);
    assert.equal(json404.batchesTotal, 1);

    globalThis.fetch = async () =>
      new Response(
        JSON.stringify({
          error: {
            status: "RESOURCE_EXHAUSTED",
            message: "Quota exceeded. See https://ai.google.dev/gemini-api/docs/rate-limits",
          },
        }),
        { status: 429 }
      );
    const res429 = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.8" },
        body: JSON.stringify({ paragraphs: [{ index: 0, text: "Uji.", localRole: "body" }] }),
      })
    );
    assert.equal(res429.status, 429);
    const json429 = await res429.json();
    assert.ok(
      json429.reason.includes("gemini-3.5-flash-lite: 429 (kuota)") &&
        !json429.reason.includes("https://"),
      `Expected concise 429 reason without URL dump, got ${json429.reason}`
    );

    globalThis.fetch = async () => {
      const err = new Error("Aborted");
      err.name = "TimeoutError";
      throw err;
    };
    const resTimeout = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.9" },
        body: JSON.stringify({ paragraphs: [{ index: 0, text: "Uji.", localRole: "body" }] }),
      })
    );
    assert.equal(resTimeout.status, 504);
    const jsonTimeout = await resTimeout.json();
    assert.ok(
      jsonTimeout.reason.includes("gemini-3.5-flash-lite: Timeout"),
      `Expected concise per-model timeout diagnostic, got ${jsonTimeout.reason}`
    );
    assert.equal(jsonTimeout.batchesCompleted, 0);
    modelCooldownUntil.clear();

    // D. Client fallback when /api/ai-analyze fails (network / 503) + English response sanitizer check
    const enSanitized = sanitizeRawAiResponse({
      documentLanguage: "en",
      detectedProperNouns: ["Harvard"],
      paragraphDecisions: [{ index: 0, italicTerms: ["software"] }],
      roleSuggestions: [{ index: 0, suggestedRole: "h1", confidence: "high" }],
    });
    assert.equal(enSanitized.paragraphDecisions.length, 0, "English doc sanitizer must strip paragraphDecisions");
    assert.equal(enSanitized.roleSuggestions.length, 0, "English doc sanitizer must strip roleSuggestions");

    const hybridZip = new JSZip();
    hybridZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    hybridZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    hybridZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
    );
    hybridZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>LEMBAR PENGESAHAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Disetujui pada tanggal 10 Januari oleh Pendamping dan Dekan.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>MOTTO</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Motto kami membantu pelanggan dengan software sederhana.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>PERNYATAAN KEASLIAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Karya ini selesai pada tanggal 12 Maret tanpa plagiarisme.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>KATA PENGANTAR</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Terima kasih untuk Pendamping dan anggaran dukungan software uji.</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t xml:space="preserve">Penelitian di PT Nusantara Smart Logistics meneliti uji in vitro, pencatatan accrual basis, asas actus reus (Brown et al., 2021; Smith, 2020), investasi modal, serta komponen modal dialog untuk pelanggan tunggal secara massal daring melalui sistem web normalisasi dan label produk pada tanggal tersebut. . Lampiran https://example.com/api serta laporan_keuangan.csv memakai API HTML dan user_id_key.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>BAB IITINJAUAN PUSTAKA</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Tinjauan Farmakologi Klinis</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Pengujian memakai alur workflow dan database terpisah.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Tabel 1. Hasil Evaluasi Klinis</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Sumber: Olahan Data Peneliti (2025)</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
        `</w:body></w:document>`
    );

    const hybridBuf = await hybridZip.generateAsync({ type: "nodebuffer" });
    const hybridFile = new File([hybridBuf], "lintas-jurusan.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const rule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    const preBlocks = await classifyDocxBlocksForAnalysis(hybridFile, rule);

    // Simulate client API 404 with diagnostic reason -> clean fallback-local carrying exact reason & batchesCompleted=0
    globalThis.fetch = async () =>
      new Response(
        JSON.stringify({
          error: "AI_UPSTREAM_ERROR",
          status: 404,
          reason: "gemini-3.5-flash-lite: HTTP 404 (NOT_FOUND)",
        }),
        { status: 502 }
      );
    const fallbackResult = await analyzeDocumentWithAi(hybridFile, preBlocks);
    assert.equal(fallbackResult.source, "fallback-local");
    assert.equal(fallbackResult.batchesCompleted, 0);
    assert.equal(fallbackResult.batchesTotal, 1);
    assert.ok(fallbackResult.fallbackReason?.includes("HTTP 404"));
    assert.ok(fallbackResult.warning?.includes("HTTP 404"));

    const routeSource = fs.readFileSync(
      path.join(PROJECT_ROOT, "src/app/api/ai-analyze/route.ts"),
      "utf8"
    );
    assert.equal(
      /(?:anyOf|oneOf|additionalProperties|2\.5-flash)/i.test(routeSource),
      false,
      "route.ts must comply strictly with Gemini OpenAPI 3.0 subset and exclude 2.5-flash"
    );
    assert.equal(
      /thinkingLevel:\s*["'](?:MEDIUM|HIGH)["']/i.test(routeSource),
      false,
      "route.ts must NEVER send heavy MEDIUM/HIGH thinkingLevel"
    );

    // Client-side single 1200ms retry when API returns 429 before succeeding cleanly
    let client429Attempts = 0;
    const client429Start = Date.now();
    globalThis.fetch = async () => {
      client429Attempts++;
      if (client429Attempts === 1) {
        return new Response(JSON.stringify({ error: "AI_UPSTREAM_ERROR", reason: "Rate limit 429" }), { status: 429 });
      }
      return new Response(
        JSON.stringify({
          documentLanguage: "id",
          detectedProperNouns: [],
          bab1StartIndex: 8,
          modelUsed: "gemini-3.7-flash",
          fallbackOccurred: false,
          paragraphDecisions: [],
          editorialWarnings: [],
          source: "ai",
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    const client429Res = await analyzeDocumentWithAi(hybridFile, preBlocks, undefined, rule);
    assert.equal(client429Attempts, 2, "Client must retry once after 1200ms on HTTP 429");
    assert.ok(Date.now() - client429Start >= 1100, "Client 429 retry must wait ~1200ms");
    assert.equal(client429Res.source, "ai");

    // Simulate /api/ai-analyze returning single combined call for short docs (<= 45 paragraphs & <= 14k chars) INCLUDING KBBI/URL/citation traps
    let sawPass1 = false;
    let sawPass2 = false;
    let hybridFetchCount = 0;
    globalThis.fetch = async (_url, init) => {
      hybridFetchCount++;
      const reqPayload = JSON.parse(String(init?.body ?? "{}"));
      const sentItems =
        reqPayload.mode === "pass1-map"
          ? reqPayload.outline ?? []
          : reqPayload.paragraphs ?? [];
      const sentTexts = sentItems.map((p) => p.text);
      for (const excludedText of [/Pendamping dan Dekan/i, /plagiarisme/i]) {
        assert.equal(
          sentTexts.some((t) => excludedText.test(t)),
          false,
          `Pengesahan/Pernyataan Keaslian (${excludedText}) must never be uploaded to AI`
        );
      }
      if (reqPayload.mode === "pass1-map") {
        sawPass1 = true;
        return new Response(
          JSON.stringify({ source: "ai", documentMap: {}, modelUsed: "gemini-3.7-flash" }),
          { status: 200 }
        );
      }
      sawPass2 = true;
      assert.equal(reqPayload.activeRules?.presetName, rule.name);
      return new Response(
        JSON.stringify({
          documentLanguage: "id",
          detectedProperNouns: ["PT Nusantara Smart Logistics"],
          bab1StartIndex: 8,
          requestedModel: "gemini-3.7-flash",
          modelUsed: "gemini-3.7-flash",
          fallbackOccurred: false,
          paragraphDecisions: [
            {
              index: 2,
              role: "front_matter_title",
              pageBreakBefore: true,
              alignment: "center",
              italicTerms: [],
            },
            {
              index: 3,
              role: "front_matter_body",
              alignment: "center",
              italicTerms: ["software"], // must stay guarded out on front_matter_body!
            },
            {
              index: 9,
              role: "body",
              italicTerms: [
                "in vitro",
                "accrual basis",
                "actus reus",
                "modal dialog",
                "et al.",
                "pelanggan",
                "tanggal",
                "Pendamping",
                "Motto",
                "https://example.com/api",
                "laporan_keuangan.csv",
                "Brown",
                "Smart",
              ],
              excludeTerms: ["modal"],
            },
            {
              index: 10,
              role: "heading1",
              pageBreakBefore: true,
              alignment: "center",
              numberingFix: "BAB II TINJAUAN PUSTAKA",
              italicTerms: [],
            },
            {
              index: 11,
              role: "heading2",
              alignment: "left",
              italicTerms: [],
            },
            {
              index: 12,
              role: "body",
              italicTerms: [],
              excludeTerms: ["workflow"],
            },
            {
              index: 13,
              role: "caption_table",
              alignment: "center",
              italicTerms: [],
            },
            {
              index: 14,
              role: "table_source",
              alignment: "left",
              italicTerms: [],
            },
          ],
          editorialWarnings: [],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };

    const aiAnalysis = await analyzeDocumentWithAi(hybridFile, preBlocks, undefined, rule);
    assert.equal(sawPass1, false, "Short doc (<=45 paragraphs, <=14k chars) must skip separate Pass 1 request");
    assert.equal(sawPass2, true, "analyzeDocumentWithAi must execute combined pass2-audit");
    assert.equal(hybridFetchCount, 1, `Expected 1 combined AI call for short doc, got ${hybridFetchCount}`);
    assert.equal(aiAnalysis.source, "ai");
    assert.equal(aiAnalysis.modelUsed, "gemini-3.7-flash");
    assert.equal(aiAnalysis.bab1StartIndex, 8);

    // 1. Mode Standar (Non-AI): Clean typography/margins/headings, ZERO foreign italics, ZERO text/numbering edits, ZERO forced pageBreakBefore/keepNext
    const fixedStandardBlob = await autoFixDocx(hybridFile, rule, { mode: "standard" });
    const stdZip = await JSZip.loadAsync(await fixedStandardBlob.arrayBuffer());
    const stdDoc = parser.parseFromString(
      await stdZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const stdPs = Array.from(stdDoc.getElementsByTagNameNS(W_NS, "p"));
    const collectItalicRunsText = (pEl) => {
      const styled = [];
      for (const r of directChildren(pEl, "r")) {
        const t = getParaText(r);
        if (!t) continue;
        const rPr = directChild(r, "rPr");
        const iEl = directChild(rPr, "i");
        const isIt = Boolean(iEl && attrW(iEl, "val") !== "0" && attrW(iEl, "val") !== "false");
        styled.push({ text: t, italic: isIt });
      }
      return styled;
    };
    const stdBody9 = stdPs.find((p) => getParaText(p).includes("PT Nusantara Smart Logistics"));
    assert.equal(
      collectItalicRunsText(stdBody9).some((rs) => rs.italic),
      false,
      "Mode Standar must perform ZERO foreign-word italicization"
    );
    const stdBody12 = stdPs.find((p) => getParaText(p).includes("alur workflow dan database"));
    assert.equal(
      collectItalicRunsText(stdBody12).some((rs) => rs.italic),
      false,
      "Mode Standar must keep workflow/database non-italic (EYD is AI-only)"
    );
    assert.ok(
      stdPs.some((p) => getParaText(p) === "BAB IITINJAUAN PUSTAKA"),
      "Mode Standar must NOT rewrite text/numbering spacing"
    );
    assert.ok(
      getParaText(stdBody9).includes(". ."),
      "Mode Standar must NOT mutate stray double periods in body prose"
    );
    const stdBab1 = stdPs.find((p) => getParaText(p) === "BAB I PENDAHULUAN");
    assert.equal(
      directChild(directChild(stdBab1, "pPr"), "pageBreakBefore"),
      null,
      "Mode Standar must NOT force speculative pageBreakBefore"
    );

    // 2. Mode AI Pintar ("Siap Jadi"): Elevated structure, numberingFix, stray dot cleanup, keepNext, pageBreakBefore & EYD italics
    let aiStats = null;
    const fixedHybridBlob = await autoFixDocx(hybridFile, rule, {
      mode: "ai",
      aiAnalysis,
      onStats: (s) => {
        aiStats = s;
      },
    });
    assert.ok(aiStats && aiStats.headingStructureCount >= 4, `Expected AI structural upgrades >= 4, got ${JSON.stringify(aiStats)}`);
    assert.ok(aiStats.pageBreakCount >= 1, `Expected pageBreakCount >= 1, got ${JSON.stringify(aiStats)}`);
    assert.ok(aiStats.numberingFixCount >= 1 && (aiStats.numberingFixCount + aiStats.typoFixedCount) >= 2, `Expected numbering + typo fixes >= 2, got ${JSON.stringify(aiStats)}`);
    assert.ok(aiStats.foreignItalicCount >= 4, `Expected foreignItalicCount >= 4, got ${JSON.stringify(aiStats)}`);

    const fixedZip = await JSZip.loadAsync(await fixedHybridBlob.arrayBuffer());
    const fixedXml = await fixedZip.file("word/document.xml").async("text");
    const fixedDoc = parser.parseFromString(fixedXml, "application/xml");
    const fixedPs = Array.from(fixedDoc.getElementsByTagNameNS(W_NS, "p"));

    const bab2Fixed = fixedPs.find((p) => getParaText(p) === "BAB II TINJAUAN PUSTAKA");
    assert.ok(bab2Fixed, "Mode AI must fix stuck heading 'BAB IITINJAUAN PUSTAKA' -> 'BAB II TINJAUAN PUSTAKA'");
    assert.equal(attrW(directChild(directChild(bab2Fixed, "pPr"), "pStyle"), "val"), "Heading1");
    assert.ok(directChild(directChild(bab2Fixed, "pPr"), "pageBreakBefore"), "BAB II must receive pageBreakBefore");
    assert.ok(directChild(directChild(bab2Fixed, "pPr"), "keepNext"), "BAB II must receive keepNext anti-orphan");

    const bodyPara = fixedPs.find((p) => getParaText(p).includes("PT Nusantara Smart Logistics"));
    assert.ok(bodyPara, "Hybrid body paragraph missing after autoFixDocx");
    assert.equal(getParaText(bodyPara).includes(". ."), false, "Mode AI must clean stray '. .' into single period");

    const aiPara12 = fixedPs.find((p) => getParaText(p).includes("alur workflow dan database"));
    const aiPara12Italics = collectItalicRunsText(aiPara12)
      .filter((rs) => rs.italic)
      .map((rs) => rs.text.trim().toLowerCase());
    assert.equal(
      aiPara12Italics.includes("workflow"),
      false,
      "AI excludeTerms must block 'workflow' from curated supplementation"
    );
    assert.equal(
      aiPara12Italics.includes("database"),
      true,
      "Omitted curated foreign term 'database' must be supplemented on Indonesian body paragraphs"
    );

    const mottoBody = fixedPs.find((p) => getParaText(p).includes("Motto kami membantu pelanggan"));
    assert.equal(
      collectItalicRunsText(mottoBody).some((rs) => rs.italic),
      false,
      "Mode AI must never italicize inside front_matter_body boilerplate"
    );

    const runStates = collectItalicRunsText(bodyPara);
    const hasRunState = (needle, expectedItalic) =>
      runStates.some(
        (rs) => rs.text.toLowerCase().includes(needle.toLowerCase()) && rs.italic === expectedItalic
      );

    for (const mustItalic of ["in vitro", "accrual basis", "actus reus", "modal dialog", "et al."]) {
      assert.ok(
        hasRunState(mustItalic, true),
        `Expected '${mustItalic}' italicized in hybrid output; runs=${JSON.stringify(runStates)}`
      );
    }
    for (const mustStayUpright of [
      "investasi modal",
      "PT Nusantara Smart Logistics",
      "pelanggan",
      "tanggal",
      "tunggal",
      "massal",
      "daring",
      "web",
      "normalisasi",
      "label",
      "https://example.com/api",
      "laporan_keuangan.csv",
      "user_id_key",
      "API",
      "Brown",
      "Smith",
    ]) {
      assert.equal(
        runStates.some((rs) => rs.italic && rs.text.toLowerCase().includes(mustStayUpright.toLowerCase())),
        false,
        `Must NOT italicize protected/KBBI/proper-noun/citation token '${mustStayUpright}'; runs=${JSON.stringify(runStates)}`
      );
    }

    // H2 blueprint ("Tinjauan Farmakologi Klinis", idx 11) must be promoted to Heading2 with keepNext in AI Mode
    const promotedH2 = fixedPs.find((p) => getParaText(p) === "Tinjauan Farmakologi Klinis");
    assert.ok(promotedH2, "Promoted heading paragraph missing");
    assert.equal(
      attrW(directChild(directChild(promotedH2, "pPr"), "pStyle"), "val"),
      "Heading2",
      "AI blueprint should format heading as Heading2 in Mode AI"
    );
    assert.ok(
      directChild(directChild(promotedH2, "pPr"), "keepNext"),
      "Heading2 must receive keepNext in Mode AI"
    );
    const tableCapP = fixedPs.find((p) => getParaText(p) === "Tabel 1. Hasil Evaluasi Klinis");
    assert.ok(tableCapP && directChild(directChild(tableCapP, "pPr"), "keepNext"), "Table caption must get keepNext");
    const srcCapP = fixedPs.find((p) => getParaText(p) === "Sumber: Olahan Data Peneliti (2025)");
    assert.ok(srcCapP && attrW(directChild(directChild(srcCapP, "pPr"), "jc"), "val") === "left", "Table source must align left");

    // Verify PPR_SEQUENCE ordering inside all paragraphs
    for (const pEl of fixedPs) {
      const pPr = directChild(pEl, "pPr");
      if (!pPr) continue;
      const tags = Array.from(pPr.childNodes)
        .filter((n) => n.nodeType === 1 && PPR_SEQUENCE.includes(n.localName))
        .map((n) => n.localName);
      for (let i = 1; i < tags.length; i++) {
        assert.ok(
          PPR_SEQUENCE.indexOf(tags[i - 1]) <= PPR_SEQUENCE.indexOf(tags[i]),
          `hybrid autoFix pPr violated PPR_SEQUENCE: ${JSON.stringify(tags)}`
        );
      }
    }

    // Strict Mode (autoCorrectStructure: false) must IGNORE roleSuggestions
    const fixedStrictBlob = await autoFixDocx(hybridFile, rule, {
      autoCorrectStructure: false,
      aiAnalysis,
    });
    const strictZip = await JSZip.loadAsync(await fixedStrictBlob.arrayBuffer());
    const strictDoc = parser.parseFromString(
      await strictZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const strictHeading = Array.from(strictDoc.getElementsByTagNameNS(W_NS, "p")).find(
      (p) => getParaText(p) === "Tinjauan Farmakologi Klinis"
    );
    assert.notEqual(
      attrW(directChild(directChild(strictHeading, "pPr"), "pStyle"), "val"),
      "Heading2",
      "Strict Mode must ignore AI roleSuggestions"
    );

    // F. English document (documentLanguage: "en") -> zero foreign italic mutations
    const enZip = new JSZip();
    enZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    enZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    enZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
    );
    enZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>This empirical study evaluates machine learning workflows across distributed healthcare systems.</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>` +
        `</w:body></w:document>`
    );
    const enBuf = await enZip.generateAsync({ type: "nodebuffer" });
    const enFile = new File([enBuf], "english-paper.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const fixedEnBlob = await autoFixDocx(enFile, rule, {
      aiAnalysis: {
        documentLanguage: "en",
        detectedProperNouns: [],
        paragraphDecisions: [{ index: 0, italicTerms: ["machine learning", "workflows"] }],
        roleSuggestions: [],
        source: "ai",
      },
    });
    const fixedEnZip = await JSZip.loadAsync(await fixedEnBlob.arrayBuffer());
    const fixedEnDoc = parser.parseFromString(
      await fixedEnZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const enItalicNodes = Array.from(fixedEnDoc.getElementsByTagNameNS(W_NS, "i")).filter(
      (iEl) => attrW(iEl, "val") !== "0" && attrW(iEl, "val") !== "false"
    );
    assert.equal(enItalicNodes.length, 0, "English document must have 0 italicized runs when documentLanguage==='en'");

    // G. Regression check for Cover sectPr placement after "Tahun 2025", zero double break after sectPr,
    // preset center enforcement for H1/front_matter_title, protected headings (DAFTAR PUSTAKA/LAMPIRAN),
    // multi-word foreign phrases, and Mode Standar exact 4-4-3-3 cm margins.
    const layoutFixZip = new JSZip();
    layoutFixZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    layoutFixZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    layoutFixZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style></w:styles>`
    );
    layoutFixZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>ANALISIS SISTEM INFORMASI</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Disusun oleh: Budi</w:t></w:r></w:p>` +
        `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>FAKULTAS ILMU KOMPUTER</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Tahun 2025</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>` +
        `<w:p/>` +
        `<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t xml:space="preserve">BAB 1 PENDAHULUAN\t1</w:t></w:r></w:p>` +
        `<w:p/>` +
        `<w:p><w:pPr><w:pageBreakBefore/><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t xml:space="preserve">Penelitian memanfaatkan dashboard monitoring serta algoritma machine learning dan raw data pada Gantt chart.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>BAB 2</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>TINJAUAN PUSTAKA</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>[1] Pressman, R. S. (2020). Software Engineering. McGraw-Hill.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2250" w:right="1680" w:bottom="1680" w:left="2250"/></w:sectPr>` +
        `</w:body></w:document>`
    );

    const layoutBuf = await layoutFixZip.generateAsync({ type: "nodebuffer" });
    const layoutFile = new File([layoutBuf], "layout-regression.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    // Mode Standar must apply exact 4-4-3-3 cm (2268/2268/1701/1701 twips) even if initial margin delta <= 60 twips
    const stdLayoutBlob = await autoFixDocx(layoutFile, rule, { mode: "standard" });
    const stdLayoutZip = await JSZip.loadAsync(await stdLayoutBlob.arrayBuffer());
    const stdLayoutDoc = parser.parseFromString(
      await stdLayoutZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const stdSectPrs = Array.from(stdLayoutDoc.getElementsByTagNameNS(W_NS, "sectPr"));
    assert.ok(stdSectPrs.length >= 1, "Mode Standar must preserve sectPr");
    for (const sp of stdSectPrs) {
      const pgMar = directChild(sp, "pgMar");
      assert.equal(attrW(pgMar, "top"), "2268", "Mode Standar top margin must be exact 2268 twips (4 cm)");
      assert.equal(attrW(pgMar, "left"), "2268", "Mode Standar left margin must be exact 2268 twips (4 cm)");
      assert.equal(attrW(pgMar, "right"), "1701", "Mode Standar right margin must be exact 1701 twips (3 cm)");
      assert.equal(attrW(pgMar, "bottom"), "1701", "Mode Standar bottom margin must be exact 1701 twips (3 cm)");
    }

    // Mode AI with adversarial alignment:"left" & role:"bibliography" on major headings
    const aiLayoutAnalysis = {
      documentLanguage: "id",
      detectedProperNouns: [],
      bab1StartIndex: 9,
      roleSuggestions: [],
      source: "ai",
      modelUsed: "gemini-3.7-flash",
      paragraphDecisions: [
        { index: 6, role: "front_matter_title", pageBreakBefore: true, alignment: "left", italicTerms: [] },
        { index: 9, role: "heading1", pageBreakBefore: true, alignment: "left", italicTerms: [] },
        {
          index: 10,
          role: "body",
          italicTerms: ["dashboard monitoring", "machine learning", "raw data", "Gantt chart"],
        },
        { index: 11, role: "heading1", pageBreakBefore: true, alignment: "left", italicTerms: [] },
        { index: 12, role: "heading1", pageBreakBefore: true, alignment: "left", italicTerms: [] },
        { index: 13, role: "bibliography", pageBreakBefore: true, alignment: "left", italicTerms: [] },
        { index: 14, role: "bibliography", italicTerms: [] },
        { index: 15, role: "bibliography", pageBreakBefore: true, alignment: "left", italicTerms: [] },
      ],
    };

    const fixedLayoutBlob = await autoFixDocx(layoutFile, rule, {
      mode: "ai",
      aiAnalysis: aiLayoutAnalysis,
    });
    const fixedLayoutZip = await JSZip.loadAsync(await fixedLayoutBlob.arrayBuffer());
    const fixedLayoutDoc = parser.parseFromString(
      await fixedLayoutZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const fixedLayoutPs = Array.from(fixedLayoutDoc.getElementsByTagNameNS(W_NS, "p"));

    const facultyP = fixedLayoutPs.find((p) => getParaText(p) === "FAKULTAS ILMU KOMPUTER");
    const yearP = fixedLayoutPs.find((p) => getParaText(p) === "Tahun 2025");
    assert.ok(facultyP && yearP, "Cover faculty & year paragraphs must exist");
    assert.equal(
      directChild(directChild(facultyP, "pPr"), "sectPr"),
      null,
      "Cover sectPr must NOT precede trailing cover line 'Tahun 2025'"
    );
    assert.ok(
      directChild(directChild(yearP, "pPr"), "sectPr"),
      "Cover sectPr must be placed AFTER trailing cover line 'Tahun 2025'"
    );

    const daftarIsiP = fixedLayoutPs.find((p) => getParaText(p) === "DAFTAR ISI");
    const bab1P = fixedLayoutPs.find((p) => getParaText(p) === "BAB I PENDAHULUAN");
    const bab2P = fixedLayoutPs.find((p) => getParaText(p).includes("BAB II") && getParaText(p).includes("TINJAUAN PUSTAKA"));
    const tocBab1P = fixedLayoutPs.find((p) => getParaText(p).includes("BAB I PENDAHULUAN") && p !== bab1P);
    const daftarPustakaP = fixedLayoutPs.find((p) => getParaText(p) === "DAFTAR PUSTAKA");
    const refItemP = fixedLayoutPs.find((p) => getParaText(p).includes("Pressman"));
    const lampiranP = fixedLayoutPs.find((p) => getParaText(p) === "LAMPIRAN");

    assert.ok(tocBab1P, "Static TOC 'BAB 1 PENDAHULUAN' must normalize to 'BAB I PENDAHULUAN'");
    assert.equal(
      directChild(directChild(daftarIsiP, "pPr"), "pageBreakBefore"),
      null,
      "DAFTAR ISI immediately after Cover sectPr must NOT also have pageBreakBefore"
    );
    assert.equal(
      directChild(directChild(bab1P, "pPr"), "pageBreakBefore"),
      null,
      "BAB I immediately after TOC sectPr must NOT also have pageBreakBefore"
    );
    assert.ok(
      directChild(directChild(bab2P, "pPr"), "pageBreakBefore"),
      "BAB II not directly after sectPr must keep pageBreakBefore"
    );
    assert.ok(
      directChild(directChild(daftarPustakaP, "pPr"), "pageBreakBefore"),
      "DAFTAR PUSTAKA not directly after sectPr must receive pageBreakBefore"
    );

    for (const [label, pEl] of [
      ["DAFTAR ISI", daftarIsiP],
      ["BAB I PENDAHULUAN", bab1P],
      ["BAB II TINJAUAN PUSTAKA", bab2P],
      ["DAFTAR PUSTAKA", daftarPustakaP],
      ["LAMPIRAN", lampiranP],
    ]) {
      assert.equal(
        attrW(directChild(directChild(pEl, "pPr"), "jc"), "val"),
        "center",
        `${label} must enforce preset center alignment even if AI suggested left`
      );
      assert.equal(
        attrW(directChild(directChild(pEl, "pPr"), "pStyle"), "val"),
        "Heading1",
        `${label} must keep pStyle=Heading1`
      );
    }

    for (const [label, hEl] of [
      ["DAFTAR PUSTAKA", daftarPustakaP],
      ["LAMPIRAN", lampiranP],
    ]) {
      const hPPr = directChild(hEl, "pPr");
      const hInd = directChild(hPPr, "ind");
      assert.equal(
        attrW(hInd, "hanging"),
        null,
        `${label} must NEVER receive bibliography hanging indent`
      );
      assert.ok(directChild(hPPr, "keepNext"), `${label} must keep anti-orphan keepNext`);
    }
    assert.equal(
      attrW(directChild(directChild(refItemP, "pPr"), "ind"), "hanging"),
      "720",
      "Bibliography reference entry after DAFTAR PUSTAKA must get 720 twip hanging indent"
    );

    const phraseBodyP = fixedLayoutPs.find((p) =>
      getParaText(p).includes("dashboard monitoring")
    );
    const phraseRuns = collectItalicRunsText(phraseBodyP);
    for (const phrase of [
      "dashboard monitoring",
      "machine learning",
      "raw data",
      "Gantt chart",
    ]) {
      assert.ok(
        phraseRuns.some(
          (rs) => rs.italic && rs.text.toLowerCase().includes(phrase.toLowerCase())
        ),
        `Expected multi-word foreign phrase '${phrase}' italicized as complete phrase; runs=${JSON.stringify(phraseRuns)}`
      );
    }
  } finally {
    modelCooldownUntil.clear();
    globalThis.fetch = origFetch;
    if (prevApiKey === undefined) delete process.env.GEMINI_API_KEY;
    else process.env.GEMINI_API_KEY = prevApiKey;
    if (prevApiKeys === undefined) delete process.env.GEMINI_API_KEYS;
    else process.env.GEMINI_API_KEYS = prevApiKeys;
    if (prevModel === undefined) delete process.env.GEMINI_MODEL;
    else process.env.GEMINI_MODEL = prevModel;
    if (prevTier === undefined) delete process.env.GEMINI_API_TIER;
    else process.env.GEMINI_API_TIER = prevTier;
    if (prevStructuralModel === undefined) delete process.env.GEMINI_STRUCTURAL_MODEL;
    else process.env.GEMINI_STRUCTURAL_MODEL = prevStructuralModel;
    if (prevBatchModel === undefined) delete process.env.GEMINI_BATCH_MODEL;
    else process.env.GEMINI_BATCH_MODEL = prevBatchModel;
  }
}

async function verifyPaginationSynchronization() {
  const rule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
  const reportZip = new JSZip();
  reportZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  reportZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  reportZip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`
  );
  reportZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style></w:styles>`
  );
  reportZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>RANCANG BANGUN SISTEM INFORMASI</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Tahun 2025</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>` +
      `<w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="7938"/></w:tabs></w:pPr><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>1</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="7938"/></w:tabs></w:pPr><w:r><w:t>BAB 2 TINJAUAN PUSTAKA</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>2</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Isi bab satu menjelaskan latar belakang masalah.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>BAB 2 TINJAUAN PUSTAKA</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Isi bab dua menjelaskan teori pendukung.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Sommerville, I. (2016). Software Engineering (10th ed.). Pearson.</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
      `</w:body></w:document>`
  );

  const srcBuf = await reportZip.generateAsync({ type: "nodebuffer" });
  const srcFile = new File([srcBuf], "five-page-sync.docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });

  const fixedBlob = await autoFixDocx(srcFile, rule);
  const outZip = await JSZip.loadAsync(await fixedBlob.arrayBuffer());

  // 1. Verify word/settings.xml has <w:updateFields w:val="true"/> + rels + content types
  const settingsEntry = outZip.file("word/settings.xml");
  assert.ok(settingsEntry, "word/settings.xml must exist in fixed DOCX");
  const settingsDoc = parser.parseFromString(await settingsEntry.async("text"), "application/xml");
  const updateFieldsNodes = settingsDoc.getElementsByTagNameNS(W_NS, "updateFields");
  assert.equal(updateFieldsNodes.length, 1, "word/settings.xml must declare w:updateFields");
  assert.equal(attrW(updateFieldsNodes[0], "val"), "true", "w:updateFields must have w:val='true'");
  const relsXmlText = await outZip.file("word/_rels/document.xml.rels").async("text");
  assert.ok(relsXmlText.includes("relationships/settings"), "document.xml.rels must register settings relationship");
  const ctXmlText = await outZip.file("[Content_Types].xml").async("text");
  assert.ok(ctXmlText.includes("/word/settings.xml"), "[Content_Types].xml must include /word/settings.xml override");

  // 2. Verify exact <w:sectPr> / <w:pgNumType> rules & extracted pagination plan -> ["", "ii", "1", "2", "3"]
  const plan = await extractDocxPaginationPlan(fixedBlob);
  assert.equal(plan.sections.length, 3, `Expected 3 OOXML sections (Cover, Front Matter, Body), got ${plan.sections.length}`);
  assert.equal(plan.sections[0].titlePg, true, "Section 0 (Cover) must set titlePg");
  assert.equal(plan.sections[0].defaultFooter, null, "Section 0 (Cover) must not attach page number footer");
  assert.equal(plan.sections[1].pgNumFmt, "lowerRoman", "Section 1 (Daftar Isi) must use lowerRoman");
  assert.equal(plan.sections[1].pgNumStart, 2, "Section 1 (Daftar Isi) must start at 2 ('ii')");
  assert.equal(plan.sections[2].pgNumFmt, "decimal", "Section 2 (BAB 1..Pustaka) must reset to decimal");
  assert.equal(plan.sections[2].pgNumStart, 1, "Section 2 (BAB 1..Pustaka) must start at 1");

  // Simulate 5 rendered pages across Cover (sec 0), Daftar Isi (sec 1), BAB 1 (sec 2), BAB 2 (sec 2), Daftar Pustaka (sec 2)
  const placements = computePageNumberPlacements(
    plan,
    [
      { sectionIndex: 0 },
      { sectionIndex: 1 },
      { sectionIndex: 2 },
      { sectionIndex: 2, isContinuationOfPreviousPage: true },
      { sectionIndex: 2, isContinuationOfPreviousPage: true },
    ],
    rule
  );

  assert.deepEqual(
    placements.map((p) => p.label),
    ["", "ii", "1", "2", "3"],
    "5-page report must yield identical page labels ['', 'ii', '1', '2', '3'] across DOCX and PDF/Preview"
  );
  assert.equal(placements[0].placement, "none");
  for (const idx of [1, 2, 3, 4]) {
    assert.equal(placements[idx].placement, "footer");
    assert.equal(placements[idx].align, "center");
    assert.equal(placements[idx].fontSizePt, 12, "Footer PDF font size must match 12pt preset (w:sz='24')");
    assert.equal(mapDocxFontToJsPdf(placements[idx].fontFamily), "times", "Footer PDF font must resolve to Times");
    assert.ok(
      Math.abs(placements[idx].footerDistanceMm - 12.7) < 0.2,
      `Footer distance must match 720 twips (~12.7mm), got ${placements[idx].footerDistanceMm}`
    );
  }

  // Verify TOC right-aligned dot-leader tabs are extracted intact
  assert.equal(plan.tocTabs.length, 2, "Expected 2 TOC tab specs in Daftar Isi");
  for (const tabSpec of plan.tocTabs) {
    assert.equal(tabSpec.align, "right");
    assert.equal(tabSpec.leader, "dot");
    assert.ok(tabSpec.posPt > 350, `Expected printable right tab stop > 350pt, got ${tabSpec.posPt}`);
  }
  assert.equal(formatDocxPageNumber(2, "lowerRoman"), "ii");
}

async function verifyTemplateIdentityAndPreservation() {
  const tplZip = new JSZip();
  tplZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`
  );
  tplZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  tplZip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>`
  );
  tplZip.file(
    "word/footer1.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W_NS}"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>`
  );
  tplZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}">` +
      `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>` +
      `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:ind w:firstLine="720"/><w:jc w:val="both"/></w:pPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="NoSpacing"><w:name w:val="No Spacing"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="0"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>` +
      `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/><w:spacing w:line="480" w:lineRule="auto" w:after="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>` +
      `</w:styles>`
  );
  tplZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>` +
      // Cover section (compact margins 2.54 cm = 1440 twips, different from body 4-4-3-3)
      `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:t>SKRIPSI</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="0"/><w:jc w:val="center"/></w:pPr><w:r><w:t>PERANCANGAN SISTEM AKADEMIK</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="0"/><w:jc w:val="center"/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:titlePg/></w:sectPr></w:pPr><w:r><w:t>Tahun 2025</w:t></w:r></w:p>` +
      // Front-matter section (lowerRoman start=2, 4-4-3-3 margins) with NoSpacing Pengesahan & manual br before HALAMAN MOTTO & KATA PENGANTAR
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HALAMAN PENGESAHAN</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="NoSpacing"/></w:pPr><w:r><w:t>Lembar pengesahan ini disusun dengan spasi rapat agar pas satu halaman dan tidak melompat ke halaman berikut.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:br w:type="page"/></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HALAMAN MOTTO</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Belajar sepanjang hayat untuk membangun ilmu pengetahuan yang bermanfaat.</w:t><w:br w:type="page"/></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>KATA PENGANTAR</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Puji syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas terselesaikannya laporan ini.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268" w:header="720" w:footer="720" w:gutter="0"/><w:pgNumType w:fmt="lowerRoman" w:start="2"/></w:sectPr></w:pPr></w:p>` +
      // Main body section (BAB I inherits Normal 2.0, after=0, firstLine=720, Heading1 inherits 12pt)
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Perkembangan teknologi informasi mendorong penggunaan framework dan tools modern dalam pengembangan sistem akademik berbasis web secara terstruktur dan terukur.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268" w:header="720" w:footer="720" w:gutter="0"/><w:pgNumType w:fmt="decimal" w:start="1"/></w:sectPr></w:pPr><w:r><w:t>Penelitian ini mengevaluasi penerapan coding standard dan equation dokumentasi teknis pada institusi pendidikan tinggi di Indonesia.</w:t></w:r></w:p>` +
      // Landscape section with rotated binding margins
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Tabel lampiran disajikan dalam orientasi landscape agar seluruh kolom data terbaca jelas.</w:t></w:r></w:p>` +
      `<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="2268" w:right="2268" w:bottom="1701" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/><w:pgNumType w:fmt="decimal"/></w:sectPr>` +
      `</w:body></w:document>`
  );

  const tplBuf = await tplZip.generateAsync({ type: "nodebuffer" });
  const tplFile = new File([tplBuf], "Template_DoubleSpacing_12pt.docx", {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });

  // 1. Extract template rule & verify styles.xml inheritance + margin/pagination detection
  const extracted = await extractRuleFromTemplate(tplFile, { autoCorrectStructure: true });
  assert.equal(extracted.rule.lineSpacing, 2, "Extracted lineSpacing must be 2.0 (line=480), not polluted by front-matter NoSpacing");
  assert.equal(extracted.rule.spaceAfterPt, 0, "Extracted spaceAfterPt must preserve explicit 0, never fallback to 6pt");
  assert.ok(
    Math.abs(extracted.rule.firstLineIndentCm - 1.27) <= 0.02,
    `Extracted firstLineIndentCm must be ~1.27 cm (720 twips), got ${extracted.rule.firstLineIndentCm}`
  );
  assert.equal(extracted.rule.headings.h1Pt, 12, "Heading1 inheriting Normal via w:basedOn must extract as 12pt, not 14pt");
  assert.deepEqual(
    extracted.rule.marginsCm,
    { top: 4, bottom: 3, left: 4, right: 3 },
    "Extracted marginsCm must pick main body portrait 4-4-3-3, not cover or landscape margins"
  );
  assert.equal(extracted.rule.pageNumbering?.mode, "kampus");
  assert.equal(extracted.rule.pageNumbering?.frontMatterRoman, true);

  // 2. Identity test in BOTH Mode Standar and Mode AI Pintar
  const mockAiForTpl = {
    documentLanguage: "id",
    detectedProperNouns: [],
    bab1StartIndex: 11,
    roleSuggestions: [],
    source: "ai",
    modelUsed: "gemini-3.7-flash",
    paragraphDecisions: [
      { index: 6, role: "front_matter_title", pageBreakBefore: true, alignment: "center", italicTerms: [] },
      { index: 8, role: "front_matter_title", pageBreakBefore: true, alignment: "center", italicTerms: [] },
      { index: 12, role: "body", italicTerms: ["framework", "tools", "web"] },
      { index: 13, role: "body", italicTerms: ["coding", "equation"] },
    ],
  };

  for (const [label, opts] of [
    ["template-identity-standard", { mode: "standard" }],
    ["template-identity-ai", { mode: "ai", aiAnalysis: mockAiForTpl }],
  ]) {
    const fixedBlob = await autoFixDocx(tplFile, extracted.rule, opts);
    const outZip = await JSZip.loadAsync(await fixedBlob.arrayBuffer());
    const outDoc = parser.parseFromString(await outZip.file("word/document.xml").async("text"), "application/xml");
    const outStyles = parser.parseFromString(await outZip.file("word/styles.xml").async("text"), "application/xml");

    const styleList = Array.from(outStyles.getElementsByTagNameNS(W_NS, "style"));
    const normalSt = styleList.find((s) => attrW(s, "styleId") === "Normal");
    const h1St = styleList.find((s) => attrW(s, "styleId") === "Heading1");
    assert.equal(attrW(directChild(directChild(normalSt, "pPr"), "spacing"), "line"), "480", `[${label}] Normal line=480`);
    assert.equal(attrW(directChild(directChild(normalSt, "pPr"), "spacing"), "after"), "0", `[${label}] Normal after=0`);
    assert.equal(attrW(directChild(directChild(normalSt, "pPr"), "ind"), "firstLine"), "720", `[${label}] Normal firstLine=720`);
    assert.equal(attrW(directChild(directChild(h1St, "pPr"), "spacing"), "line"), "480", `[${label}] Heading1 line=480`);
    assert.equal(attrW(directChild(directChild(h1St, "pPr"), "spacing"), "after"), "0", `[${label}] Heading1 after=0`);
    assert.equal(attrW(directChild(directChild(h1St, "rPr"), "sz"), "val"), "24", `[${label}] Heading1 sz=24 (12pt)`);

    const ps = Array.from(outDoc.getElementsByTagNameNS(W_NS, "p"));
    const bodyP1 = ps.find((p) => getParaText(p).includes("Perkembangan teknologi informasi"));
    assert.ok(bodyP1, `[${label}] Body paragraph 1 missing`);
    const bodySp = directChild(directChild(bodyP1, "pPr"), "spacing");
    const bodyInd = directChild(directChild(bodyP1, "pPr"), "ind");
    assert.equal(attrW(bodySp, "line"), "480", `[${label}] Body spacing line must stay 480 (2.0)`);
    assert.equal(attrW(bodySp, "after"), "0", `[${label}] Body spacing after must stay 0`);
    assert.equal(attrW(bodyInd, "firstLine"), "720", `[${label}] Body firstLine indent must stay 720`);

    const pengesahanBody = ps.find((p) => getParaText(p).includes("Lembar pengesahan ini disusun"));
    assert.ok(pengesahanBody, `[${label}] Pengesahan body missing`);
    const pengSp = directChild(directChild(pengesahanBody, "pPr"), "spacing");
    assert.ok(
      Number(attrW(pengSp, "line") ?? 240) <= 276,
      `[${label}] Front-matter NoSpacing sheet must preserve compact spacing, got ${attrW(pengSp, "line")}`
    );

    const mottoP = ps.find((p) => getParaText(p) === "HALAMAN MOTTO");
    const kataPengantarP = ps.find((p) => getParaText(p) === "KATA PENGANTAR");
    assert.equal(
      directChild(directChild(mottoP, "pPr"), "pageBreakBefore"),
      null,
      `[${label}] HALAMAN MOTTO with existing preceding <w:br w:type="page"/> must NOT receive duplicate pageBreakBefore`
    );
    assert.equal(
      directChild(directChild(kataPengantarP, "pPr"), "pageBreakBefore"),
      null,
      `[${label}] KATA PENGANTAR with existing preceding <w:br w:type="page"/> must NOT receive duplicate pageBreakBefore`
    );

    const sectPrs = Array.from(outDoc.getElementsByTagNameNS(W_NS, "sectPr"));
    const landSect = sectPrs.find((sp) => attrW(directChild(sp, "pgSz"), "orient") === "landscape");
    assert.ok(landSect, `[${label}] Landscape section must remain orient='landscape'`);
    const landMar = directChild(landSect, "pgMar");
    assert.equal(attrW(landMar, "top"), "2268", `[${label}] Landscape top margin preserved`);
    assert.equal(attrW(landMar, "left"), "1701", `[${label}] Landscape left margin preserved`);
    assert.equal(attrW(landMar, "bottom"), "1701", `[${label}] Landscape bottom margin preserved`);
    assert.equal(attrW(landMar, "right"), "2268", `[${label}] Landscape right margin preserved`);
  }
}

async function verifyTwoPassAiAndVerifier() {
  const prevApiKey = process.env.GEMINI_API_KEY;
  const prevApiKeys = process.env.GEMINI_API_KEYS;
  const prevModel = process.env.GEMINI_MODEL;
  const prevTier = process.env.GEMINI_API_TIER;
  const prevStructuralModel = process.env.GEMINI_STRUCTURAL_MODEL;
  const prevBatchModel = process.env.GEMINI_BATCH_MODEL;
  const origFetch = globalThis.fetch;

  try {
    modelCooldownUntil.clear();
    delete process.env.GEMINI_API_KEYS;
    delete process.env.GEMINI_API_TIER;
    delete process.env.GEMINI_BATCH_MODEL;
    delete process.env.GEMINI_MODEL;
    process.env.GEMINI_API_KEY = "dummy-test-key";
    process.env.GEMINI_STRUCTURAL_MODEL = "gemini-3.7-flash";

    // 1. /api/ai-analyze Pass 1 (pass1-map) + immediate 503->lite fallback on free chain [3.7 -> 3.5-lite]
    const pass1Configs = [];
    const pass1Urls = [];
    globalThis.fetch = async (url, init) => {
      const urlStr = String(url);
      pass1Urls.push(urlStr);
      const parsedBody = JSON.parse(String(init?.body ?? "{}"));
      pass1Configs.push(parsedBody.generationConfig);
      if (urlStr.includes("gemini-3.7-flash")) {
        return new Response(JSON.stringify({ error: { status: "UNAVAILABLE" } }), { status: 503 });
      }
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  { thought: true, text: "internal reasoning" },
                  {
                    text: JSON.stringify({
                      documentLanguage: "id",
                      coverRange: [0, 2],
                      frontMatterRange: [3, 6],
                      tocRange: [5, 6],
                      bab1StartIndex: 7,
                      bibliographyHeadingIndex: 70,
                      appendixHeadingIndex: 72,
                      chapterIndices: [3, 5, 7, 70, 72],
                      detectedProperNouns: ["Universitas Gadjah Mada"],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };

    const resPass1 = await aiAnalyzePost(
      new Request("http://localhost/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.0.41" },
        body: JSON.stringify({
          mode: "pass1-map",
          totalParagraphCount: 75,
          activeRules: {
            presetName: "Skripsi Indonesia",
            fontFamily: "Times New Roman",
            bodySizePt: 12,
            lineSpacing: 1.5,
            spaceAfterPt: 6,
            heading1Align: "center",
            heading1SizePt: 14,
            useRomanFrontMatter: true,
            customTemplateActive: false,
          },
          outline: [
            { index: 0, text: "SKRIPSI ANALISIS DATA", localRole: "cover", isBold: true, isCentered: true },
            { index: 2, text: "Tahun 2025", localRole: "body", isCentered: true },
            { index: 3, text: "INTISARI", localRole: "abstract-heading", isBold: true, prevHasPageBreak: true },
            { index: 5, text: "DAFTAR ISI", localRole: "toc-heading", isBold: true },
            { index: 7, text: "BAB I PENDAHULUAN", localRole: "h1", isBold: true, prevHasPageBreak: true },
            { index: 70, text: "DAFTAR PUSTAKA", localRole: "h1", isBold: true },
            { index: 72, text: "LAMPIRAN", localRole: "h1", isBold: true },
          ],
        }),
      })
    );
    assert.equal(resPass1.status, 200, "Pass 1 pass1-map must succeed via immediate 503->lite fallback");
    assert.equal(pass1Urls.length, 2, `Expected 2 attempts (3.7 -> 3.5-lite), got ${pass1Urls.length}`);
    assert.ok(pass1Urls[0].includes("gemini-3.7-flash"));
    assert.ok(pass1Urls[1].includes("gemini-3.5-flash-lite"));
    assert.equal(pass1Configs[0]?.thinkingConfig?.thinkingBudget, 512);
    assert.equal(pass1Configs[1]?.thinkingConfig, undefined, "Lite fallback MUST omit thinkingConfig on Pass 1");
    const jsonPass1 = await resPass1.json();
    assert.equal(jsonPass1.requestedModel, "gemini-3.7-flash");
    assert.equal(jsonPass1.modelUsed, "gemini-3.5-flash-lite");
    assert.equal(jsonPass1.winningModel, "gemini-3.5-flash-lite");
    assert.equal(jsonPass1.batchesCompleted, 1);
    assert.equal(jsonPass1.batchesTotal, 1);
    assert.equal(jsonPass1.fallbackOccurred, true);
    assert.ok(jsonPass1.fallbackReason?.includes("gemini-3.7-flash: 503 (padat)"), `Expected concise 503 fallbackReason on Pass 1, got ${jsonPass1.fallbackReason}`);
    assert.deepEqual(jsonPass1.documentMap.coverRange, [0, 2]);
    assert.equal(jsonPass1.documentMap.bab1StartIndex, 7);
    assert.equal(jsonPass1.documentMap.bibliographyHeadingIndex, 70);
    assert.equal(jsonPass1.documentMap.appendixHeadingIndex, 72);
    delete process.env.GEMINI_MODEL;

    // 2. Editorial warnings deduplication + Pass 2 sequential (concurrency=1, 350ms gap) multi-batch client test + Post-AI Verifier invariants
    const deduped = dedupeEditorialWarnings([
      {
        index: 12,
        category: "typo",
        snippet: "hasil belumm sesuai",
        issue: "Salah ketik kata 'belumm'",
        suggestion: "belum",
      },
      {
        index: 12,
        category: "typo",
        snippet: "hasil   belumm sesuai",
        issue: "Salah ketik   kata 'belumm'",
        suggestion: "belum",
      },
      {
        index: 15,
        category: "placeholder",
        snippet: "[ISI DATA DISINI]",
        issue: "Placeholder belum diganti",
      },
    ]);
    assert.equal(deduped.length, 2, "dedupeEditorialWarnings must collapse normalized duplicate warnings");

    const directMap = sanitizeRawAiDocumentMap(
      {
        documentLanguage: "id",
        coverRange: [0, 2],
        chapterIndices: [10, 4, 999],
        bab1StartIndex: 4,
      },
      new Set([0, 2, 4, 10]),
      12
    );
    assert.deepEqual(directMap.coverRange, [0, 2]);
    assert.deepEqual(directMap.chapterIndices, [4, 10]);

    const verifierDoc = parser.parseFromString(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
        `</w:body></w:document>`,
      "application/xml"
    );
    const vPs = Array.from(verifierDoc.getElementsByTagNameNS(W_NS, "p"));
    const vBlocks = [
      { index: 0, el: vPs[0], role: "bibliography", sectionIndex: 0, text: "DAFTAR PUSTAKA", tabText: "DAFTAR PUSTAKA", pStyleVal: "", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: true },
      { index: 1, el: vPs[1], role: "body", sectionIndex: 0, text: "LAMPIRAN", tabText: "LAMPIRAN", pStyleVal: "", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
    ];
    const vIdxMap = new WeakMap();
    vIdxMap.set(vPs[0], [0]);
    vIdxMap.set(vPs[1], [1]);
    const vSpecialMap = new WeakMap();
    vSpecialMap.set(vPs[0], "bibliography");
    const vDecMap = new WeakMap();
    vDecMap.set(vPs[0], { index: 0, role: "bibliography", alignment: "left", pageBreakBefore: true, italicTerms: [] });
    vDecMap.set(vPs[1], { index: 1, role: "body", alignment: "left", italicTerms: [] });
    verifyAndConstrainAiBlueprint(
      vBlocks,
      vIdxMap,
      {
        documentLanguage: "id",
        detectedProperNouns: [],
        bab1StartIndex: null,
        paragraphDecisions: [],
        roleSuggestions: [],
        source: "ai",
      },
      FORMAT_PRESETS.find((r) => r.id === "skripsi-4433"),
      vSpecialMap,
      vDecMap
    );
    assert.equal(vBlocks[0].role, "h1", "Direct verifier must promote DAFTAR PUSTAKA out of bibliography");
    assert.equal(vDecMap.get(vPs[0]).alignment, "center", "Direct verifier must enforce centered heading1 alignment");
    assert.equal(vDecMap.get(vPs[0]).pageBreakBefore, false, "Direct verifier must suppress duplicate pageBreakBefore after section break");
    assert.equal(vBlocks[1].role, "h1", "Direct verifier must protect LAMPIRAN as h1");
    assert.equal(vDecMap.get(vPs[1]).alignment, "center");

    const zip2Pass = new JSZip();
    zip2Pass.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    zip2Pass.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    zip2Pass.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="120"/><w:jc w:val="both"/><w:ind w:firstLine="567"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style></w:styles>`
    );

    const bodyParts = [
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>SKRIPSI</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>ANALISIS IMPLEMENTASI SISTEM</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Tahun 2025</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>`,
      `<w:p><w:r><w:t>INTISARI</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>Ringkasan ini membahas tools dan framework untuk riset akademik dengan catatan: cek angka [ISI DATA DISINI] karena belumm lengkap.</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>`,
      `<w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t xml:space="preserve">BAB I PENDAHULUAN\t1</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`,
    ];
    // Add 60 body paragraphs -> splits into 3 Pass 2 batches cleanly
    for (let i = 0; i < 60; i++) {
      const txt =
        i === 0
          ? "Penelitian menggunakan tools, framework, dan equation serta referensi e-book dan e-journal untuk pelanggan tunggal pada tanggal tertentu secara massal."
          : `Paragraf pembuktian ke-${i + 1} menjelaskan evaluasi sistem akademik berbasis data terstruktur secara menyeluruh pada lingkungan kampus.`;
      bodyParts.push(`<w:p><w:r><w:t>${txt}</w:t></w:r></w:p>`);
    }
    bodyParts.push(`<w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>`);
    bodyParts.push(`<w:p><w:r><w:t>Brown, A. et al. (2023). Academic Methods.</w:t></w:r></w:p>`);
    bodyParts.push(`<w:p><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>`);
    bodyParts.push(
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>`
    );

    zip2Pass.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${bodyParts.join("")}</w:body></w:document>`
    );
    const buf2Pass = await zip2Pass.generateAsync({ type: "nodebuffer" });
    const file2Pass = new File([buf2Pass], "twopass-test.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const skripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    const blocks2Pass = await classifyDocxBlocksForAnalysis(file2Pass, skripsiRule);

    let pass1Called = false;
    let pass2BatchCount = 0;
    let activePass2 = 0;
    let maxConcurrentPass2 = 0;
    const pass2StartTimes = [];
    const progressEvents = [];

    globalThis.fetch = async (_url, init) => {
      const payload = JSON.parse(String(init?.body ?? "{}"));
      if (payload.mode === "pass1-map") {
        pass1Called = true;
        assert.ok(payload.outline.some((n) => n.text === "Tahun 2025"));
        assert.ok(payload.outline.some((n) => n.text === "INTISARI"));
        const intisariOutline = payload.outline.find((n) => n.text === "INTISARI");
        assert.equal(intisariOutline?.prevHasPageBreak, true, "Outline must detect preceding <w:br w:type='page'/>");
        return new Response(
          JSON.stringify({
            documentMap: {
              documentLanguage: "id",
              coverRange: [0, 2],
              frontMatterRange: [3, 6],
              tocRange: [5, 6],
              bab1StartIndex: 7,
              bibliographyHeadingIndex: 68,
              appendixHeadingIndex: 70,
              chapterIndices: [3, 5, 7, 68, 70],
              detectedProperNouns: [],
            },
            requestedModel: "gemini-3.7-flash",
            modelUsed: "gemini-3.8-flash",
            fallbackOccurred: true,
            fallbackReason: "gemini-3.7-flash: HTTP 503 (Model overloaded)",
            source: "ai",
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      }

      pass2StartTimes.push(Date.now());
      pass2BatchCount++;
      activePass2++;
      maxConcurrentPass2 = Math.max(maxConcurrentPass2, activePass2);
      await new Promise((r) => setTimeout(r, 20));
      activePass2--;

      assert.equal(payload.preferredModel, "gemini-3.8-flash", "Pass 2 must reuse Pass 1 winning fallback model");
      assert.deepEqual(payload.documentMap?.coverRange, [0, 2]);
      assert.equal(payload.activeRules?.heading1Align, "center");

      const decisions = [];
      const warnings = [];
      for (const p of payload.paragraphs) {
        if (p.index === 2) {
          // Deliberate AI error: try promoting Tahun 2025 to bibliography/body
          decisions.push({ index: 2, role: "body", pageBreakBefore: true });
        } else if (p.index === 3) {
          // Deliberate AI error: INTISARI left-aligned + duplicate pageBreakBefore even though prevHasPageBreak=true! (sparse: no italicTerms)
          decisions.push({ index: 3, role: "heading1", pageBreakBefore: true, alignment: "left" });
        } else if (p.index === 5) {
          // Deliberate AI error: DAFTAR ISI left-aligned + duplicate pageBreakBefore after br=page (sparse: no italicTerms)
          decisions.push({ index: 5, role: "front_matter_title", pageBreakBefore: true, alignment: "left" });
        } else if (p.index === 8) {
          decisions.push({
            index: 8,
            role: "body",
            italicTerms: ["tools", "framework", "equation", "e-book", "e-journal", "tanggal", "pelanggan"],
          });
        } else if (p.index === 68 || p.index === 70) {
          // Deliberate AI error: mark standalone DAFTAR PUSTAKA & LAMPIRAN as bibliography/left (sparse: no italicTerms)
          decisions.push({ index: p.index, role: "bibliography", alignment: "left" });
        }
        if (p.index === 4) {
          warnings.push(
            { index: 4, category: "draft_note", snippet: "catatan: cek angka", issue: "Catatan draf pribadi tertinggal", suggestion: "Hapus catatan" },
            { index: 4, category: "placeholder", snippet: "[ISI DATA DISINI]", issue: "Placeholder belum diisi" },
            { index: 4, category: "typo", snippet: "belumm lengkap", issue: "Typo kata belumm", suggestion: "belum" }
          );
        }
      }
      return new Response(
        JSON.stringify({
          documentLanguage: "id",
          detectedProperNouns: [],
          bab1StartIndex: 7,
          paragraphDecisions: decisions,
          editorialWarnings: warnings,
          modelUsed: "gemini-3.8-flash",
          fallbackOccurred: false,
          source: "ai",
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };

    const twoPassRes = await analyzeDocumentWithAi(
      file2Pass,
      blocks2Pass,
      (ev) => progressEvents.push(ev),
      skripsiRule
    );
    assert.equal(pass1Called, true);
    assert.equal(pass2BatchCount, 3, `Expected 3 Pass 2 batches for 71 inputs (<=25 per batch), got ${pass2BatchCount}`);
    assert.equal(maxConcurrentPass2, 1, `Expected sequential Pass 2 concurrency = 1, got ${maxConcurrentPass2}`);
    assert.ok(
      pass2StartTimes[1] - pass2StartTimes[0] >= 300 &&
        pass2StartTimes[2] - pass2StartTimes[1] >= 300,
      `Expected >= 350ms gap between sequential Pass 2 calls, got diffs [${pass2StartTimes[1] - pass2StartTimes[0]}, ${pass2StartTimes[2] - pass2StartTimes[1]}]`
    );
    assert.equal(twoPassRes.requestedModel, "gemini-3.7-flash");
    assert.equal(twoPassRes.modelUsed, "gemini-3.8-flash");
    assert.equal(twoPassRes.winningModel, "gemini-3.8-flash");
    assert.equal(twoPassRes.batchesCompleted, 3);
    assert.equal(twoPassRes.batchesTotal, 3);
    assert.equal(twoPassRes.fallbackOccurred, true);
    assert.ok(twoPassRes.fallbackReason?.includes("HTTP 503"));
    assert.equal(twoPassRes.editorialWarnings?.length, 3, "Expected 3 clean editorialWarnings merged from Pass 2");
    assert.ok(progressEvents.some((e) => e.phase === "mapping"), "onProgress must signal mapping phase");

    // Apply Post-AI Verifier + autoFixDocx (with stats counter) and verify sparse decisions preserve headings & omitted body paragraphs
    let twoPassStats = null;
    const fixed2PassBlob = await autoFixDocx(file2Pass, skripsiRule, {
      mode: "ai",
      aiAnalysis: twoPassRes,
      onStats: (s) => {
        twoPassStats = s;
      },
    });
    assert.ok(
      (twoPassStats?.headingStructureCount ?? 0) >= 3,
      `Sparse decisions[] must still apply & preserve full headingStructureCount (>=3), got ${twoPassStats?.headingStructureCount}`
    );
    const fixed2PassZip = await JSZip.loadAsync(await fixed2PassBlob.arrayBuffer());
    const fixed2PassDoc = parser.parseFromString(
      await fixed2PassZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const outPs = Array.from(fixed2PassDoc.getElementsByTagNameNS(W_NS, "p"));
    const omittedBodyP = outPs.find((p) => getParaText(p).includes("Paragraf pembuktian ke-2"));
    assert.ok(omittedBodyP, "Non-listed body paragraph must stay present");
    assert.equal(
      attrW(directChild(directChild(omittedBodyP, "pPr"), "pStyle"), "val") || "Normal",
      "Normal",
      "Paragraphs omitted from sparse decisions[] must default cleanly to body/Normal"
    );

    // 3. End-to-end Hybrid 2-Model Routing + Pass 1 10s Timeout recovery + Adaptive -lite batching + Partial Batch Resilience (1/2):
    // When GEMINI_MODEL=gemini-3.7-flash: Pass 1 tries 3.7-flash (timeout -> immediately switches to 3.5-flash-lite),
    // and Pass 2 batches pack 71 paragraphs cleanly into 2 adaptive batches (<=65 each) directly on gemini-3.5-flash-lite with ZERO 3.7-flash wait!
    process.env.GEMINI_MODEL = "gemini-3.7-flash";
    // 3. End-to-end Hybrid 2-Model Routing + Pass 1 10s Timeout recovery + Adaptive -lite batching (<=90) + Partial Batch Resilience (1/2):
    // Build a 108-paragraph variant so adaptive -lite (<=90/batch) produces 2 batches cleanly (0..89, 90..).
    const partialBodyParts = bodyParts.slice(0, -3);
    for (let i = 60; i < 100; i++) {
      partialBodyParts.push(
        `<w:p><w:r><w:t>Paragraf pembuktian tambahan ke-${i + 1} menjaga konsistensi akademik.</w:t></w:r></w:p>`
      );
    }
    partialBodyParts.push(
      `<w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>Brown, A. et al. (2023). Academic Methods.</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>`,
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>`
    );
    const partialZip2Pass = new JSZip();
    partialZip2Pass.file(
      "[Content_Types].xml",
      await zip2Pass.file("[Content_Types].xml").async("text")
    );
    partialZip2Pass.file(
      "_rels/.rels",
      await zip2Pass.file("_rels/.rels").async("text")
    );
    partialZip2Pass.file(
      "word/styles.xml",
      await zip2Pass.file("word/styles.xml").async("text")
    );
    partialZip2Pass.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${partialBodyParts.join("")}</w:body></w:document>`
    );
    const partialFile2Pass = new File(
      [await partialZip2Pass.generateAsync({ type: "nodebuffer" })],
      "twopass-partial.docx",
      { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }
    );
    const partialBlocks2Pass = await classifyDocxBlocksForAnalysis(partialFile2Pass, skripsiRule);

    modelCooldownUntil.clear();
    process.env.GEMINI_STRUCTURAL_MODEL = "gemini-3.7-flash";
    process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";
    let upstreamBatchCallIndex = 0;
    const upstreamBatchModelsByPhase = [];
    globalThis.fetch = async (url, init) => {
      const urlStr = String(url);
      if (urlStr === "/api/ai-analyze") {
        const idxHeader = `10.0.1.${++upstreamBatchCallIndex}`;
        return aiAnalyzePost(
          new Request("http://localhost/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": idxHeader },
            body: init?.body,
          })
        );
      }

      const payload = JSON.parse(String(init?.body ?? "{}"));
      const userJson = JSON.parse(payload.contents[0].parts[0].text);
      const isPass1 = Array.isArray(userJson.outline);
      const phaseLabel = isPass1 ? "pass1" : `pass2:${userJson.paragraphs?.[0]?.index ?? "?"}`;
      upstreamBatchModelsByPhase.push({ phase: phaseLabel, url: urlStr });

      if (isPass1) {
        if (urlStr.includes("gemini-3.7-flash") || urlStr.includes("gemini-3.8-flash")) {
          const timeoutErr = new Error("Request timed out");
          timeoutErr.name = "TimeoutError";
          throw timeoutErr;
        }
        return new Response(
          JSON.stringify({
            candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", coverRange: [0, 2], frontMatterRange: [3, 6], tocRange: [5, 6], bab1StartIndex: 7, bibliographyHeadingIndex: 108, appendixHeadingIndex: 110, chapterIndices: [3, 5, 7, 108, 110], detectedProperNouns: [] }) }] } }],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      }

      // Final batch (3rd recall-safe Pass 2 batch on -lite, starting >= index 75) fails hard on all models to verify partial batch retention (2/3)!
      const firstIdx = userJson.paragraphs?.[0]?.index ?? 0;
      if (firstIdx >= 75) {
        return new Response(
          JSON.stringify({ error: { status: "INTERNAL", message: "Simulated partial batch outage" } }),
          { status: 500 }
        );
      }

      return new Response(
        JSON.stringify({
          candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: 7, paragraphDecisions: [{ index: 3, role: "heading1" }], editorialWarnings: [] }) }] } }],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };

    const partialRes = await analyzeDocumentWithAi(partialFile2Pass, partialBlocks2Pass, undefined, skripsiRule);
    delete process.env.GEMINI_STRUCTURAL_MODEL;
    delete process.env.GEMINI_BATCH_MODEL;
    assert.equal(partialRes.source, "ai", "Partial batch failure must preserve AI results from successful batches instead of 0 heading/struktur fallback");
    assert.equal(partialRes.winningModel, "gemini-3.5-flash-lite");
    assert.equal(partialRes.modelUsed, "gemini-3.5-flash-lite");
    assert.equal(partialRes.batchesCompleted, 2, `Expected 2/3 recall-safe batches completed, got ${partialRes.batchesCompleted}`);
    assert.equal(partialRes.batchesTotal, 3, `Expected recall-safe -lite batchesTotal=3 for 110 paras (<=38/batch), got ${partialRes.batchesTotal}`);
    assert.ok(partialRes.fallbackReason?.includes("gemini-3.7-flash: Timeout"), `Expected concise Timeout in fallbackReason, got ${partialRes.fallbackReason}`);

    const pass2SuccessCalls = upstreamBatchModelsByPhase.filter(
      (e) => e.phase === "pass2:0"
    );
    assert.equal(
      pass2SuccessCalls.length,
      1,
      `Expected 1 call on pass2:0, got ${JSON.stringify(pass2SuccessCalls)}`
    );
    assert.equal(
      pass2SuccessCalls.some((e) => e.url.includes("gemini-3.7-flash")),
      false,
      `Hybrid 2-Model Routing must run ALL Pass 2 batches directly on gemini-3.5-flash-lite without calling 3.7-flash; got ${JSON.stringify(pass2SuccessCalls)}`
    );

    // 4. Regression check: empty decisions: [] + textPatches: [] + non-empty editorialWarnings: [...]
    // (even alongside numbered chapter "1. PENDAHULUAN" after DAFTAR ISI and template rule autoCorrectStructure=false)
    // MUST STILL hydrate appliedStructureCount > 0, appliedItalicCount >= 3 (tools, framework, rule),
    // and render exact applied counters cleanly in buildAiStatusPillSummary!
    const emptySparseAiAnalysis = {
      documentLanguage: "id",
      detectedProperNouns: ["Universitas Gadjah Mada"],
      bab1StartIndex: 7,
      paragraphDecisions: [],
      roleSuggestions: [],
      documentMap: {
        documentLanguage: "id",
        coverRange: [0, 2],
        frontMatterRange: [3, 6],
        tocRange: [5, 6],
        bab1StartIndex: 7,
        bibliographyHeadingIndex: null,
        appendixHeadingIndex: null,
        chapterIndices: [3, 5, 7],
        detectedProperNouns: ["Universitas Gadjah Mada"],
      },
      editorialWarnings: [
        {
          index: 8,
          category: "typo",
          snippet: "validasi pada",
          issue: "Contoh temuan editorial non-otomatis",
          suggestion: "Periksa ejaan",
        },
        {
          index: 8,
          category: "typo",
          snippet: "metodee",
          find: "metodee",
          replace: "metode",
          issue: "Typo ejaan ganda pada 'metodee'",
        },
        {
          index: 4,
          category: "draft_note",
          snippet: "Ringkasan",
          issue: "Catatan draf contoh",
        },
      ],
      winningModel: "gemini-3.5-flash-lite",
      modelUsed: "gemini-3.5-flash-lite",
      batchesCompleted: 3,
      batchesTotal: 3,
      source: "ai",
    };

    const sparseRuleZip = new JSZip();
    sparseRuleZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
    );
    sparseRuleZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    sparseRuleZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>JUDUL PENELITIAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Tahun 2025</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>INTISARI</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Ringkasan penelitian membahas evaluasi sistem berbasis data di kampus.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t xml:space="preserve">1. PENDAHULUAN\t1</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>1. PENDAHULUAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Sistem menerapkan tools dan framework serta rule metodee validasi pada tanggal tertentu untuk pelanggan tunggal secara massal di Universitas Gadjah Mada.</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>` +
        `</w:body></w:document>`
    );
    const sparseRuleFile = new File([await sparseRuleZip.generateAsync({ type: "nodebuffer" })], "sparse-empty.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    const templateAutoCorrectRule = { ...skripsiRule, autoCorrectStructure: true, badge: "Dari Template" };
    let emptySparseAiStats = null;
    const fixedEmptySparseBlob = await autoFixDocx(sparseRuleFile, templateAutoCorrectRule, {
      mode: "ai",
      autoCorrectStructure: true,
      aiAnalysis: emptySparseAiAnalysis,
      onStats: (s) => {
        emptySparseAiStats = s;
      },
    });
    assert.ok(
      (emptySparseAiStats?.appliedStructureCount ?? 0) > 0 &&
        (emptySparseAiStats?.headingStructureCount ?? 0) > 0,
      `Even when Pass 2 returns empty decisions: [] + auto-correct template rule, Mode AI must hydrate appliedStructureCount > 0; got ${JSON.stringify(emptySparseAiStats)}`
    );

    const templateModeMurniRule = { ...skripsiRule, autoCorrectStructure: false, badge: "Dari Template" };
    let modeMurniAiStats = null;
    const modeMurniAiBlob = await autoFixDocx(sparseRuleFile, templateModeMurniRule, {
      mode: "ai",
      autoCorrectStructure: false,
      aiAnalysis: emptySparseAiAnalysis,
      onStats: (s) => {
        modeMurniAiStats = s;
      },
    });
    assert.equal(
      modeMurniAiStats?.appliedStructureCount ?? -1,
      0,
      `Mode Murni in AI Mode must NOT mutate structure; got ${JSON.stringify(modeMurniAiStats)}`
    );
    assert.equal(
      modeMurniAiStats?.pageBreakCount ?? -1,
      0,
      `Mode Murni in AI Mode must NOT inject page breaks; got ${JSON.stringify(modeMurniAiStats)}`
    );
    assert.ok(
      (modeMurniAiStats?.appliedItalicCount ?? 0) >= 3 &&
        modeMurniAiStats?.appliedPatches?.some(
          (p) => p.find === "metodee" && p.replace === "metode"
        ),
      `Mode Murni in AI Mode must STILL apply AI typos and foreign italics; got ${JSON.stringify(modeMurniAiStats)}`
    );
    const modeMurniAiXml = await (
      await JSZip.loadAsync(await modeMurniAiBlob.arrayBuffer())
    )
      .file("word/document.xml")
      .async("text");
    assert.equal(
      modeMurniAiXml.includes("metodee"),
      false,
      "Mode Murni in AI Mode must still rewrite 'metodee' -> 'metode'"
    );
    assert.ok(
      (emptySparseAiStats?.appliedItalicCount ?? 0) >= 3 &&
        (emptySparseAiStats?.foreignItalicCount ?? 0) >= 3,
      `Mode AI curated EYD after '1. PENDAHULUAN' must italicize tools/framework/rule (>=3); got ${JSON.stringify(emptySparseAiStats)}`
    );
    assert.ok(
      emptySparseAiStats?.appliedPatches?.some(
        (p) => p.find === "metodee" && p.replace === "metode"
      ),
      `Unambiguous typo warning must be promoted into appliedPatches; got ${JSON.stringify(emptySparseAiStats?.appliedPatches)}`
    );
    assert.equal(
      emptySparseAiStats?.remainingEditorialWarnings?.some((w) => w.find === "metodee"),
      false,
      "Promoted & applied typo warning must be removed from remainingEditorialWarnings"
    );
    assert.equal(
      emptySparseAiStats?.remainingEditorialWarnings?.length,
      2,
      `Expected 2 remaining warnings (non-auto typo + draft_note), got ${JSON.stringify(emptySparseAiStats?.remainingEditorialWarnings)}`
    );
    const fixedEmptyXmlText = await (
      await JSZip.loadAsync(await fixedEmptySparseBlob.arrayBuffer())
    )
      .file("word/document.xml")
      .async("text");
    assert.equal(
      fixedEmptyXmlText.includes("metodee"),
      false,
      "Promoted typo patch must rewrite 'metodee' -> 'metode' in output OOXML"
    );
    assert.ok(fixedEmptyXmlText.includes("metode "));
    const statusPillSummary = buildAiStatusPillSummary({
      source: "ai",
      winningModel: emptySparseAiAnalysis.winningModel,
      modelUsed: emptySparseAiAnalysis.modelUsed,
      batchesCompleted: emptySparseAiAnalysis.batchesCompleted,
      batchesTotal: emptySparseAiAnalysis.batchesTotal,
      editorialWarnings: emptySparseAiStats.remainingEditorialWarnings,
      stats: emptySparseAiStats,
    });
    assert.ok(
      statusPillSummary &&
        statusPillSummary.tone === "ai" &&
        !statusPillSummary.label.includes("0 heading/struktur") &&
        !statusPillSummary.label.includes("0 istilah asing EYD") &&
        statusPillSummary.label.includes(`${emptySparseAiStats.appliedStructureCount} heading/struktur`) &&
        statusPillSummary.label.includes(`${emptySparseAiStats.typoFixedCount} typo diperbaiki`) &&
        statusPillSummary.label.includes(`${emptySparseAiStats.appliedItalicCount} istilah asing EYD`) &&
        statusPillSummary.label.includes("2 temuan editorial"),
      `UI summary helper must reflect non-zero applied counts instead of raw decisions.length; got ${JSON.stringify(statusPillSummary)}`
    );
    const fixedEmptySparseDoc = parser.parseFromString(
      await (await JSZip.loadAsync(await fixedEmptySparseBlob.arrayBuffer())).file("word/document.xml").async("text"),
      "application/xml"
    );
    const sparseOutPs = Array.from(fixedEmptySparseDoc.getElementsByTagNameNS(W_NS, "p"));
    const sparseProseP = sparseOutPs.find((p) => getParaText(p).includes("tools dan framework"));
    assert.ok(sparseProseP);
    const sparseProseRuns = directChildren(sparseProseP, "r").map((r) => ({
      text: getParaText(r),
      italic: Boolean(
        directChild(directChild(r, "rPr"), "i") &&
          attrW(directChild(directChild(r, "rPr"), "i"), "val") !== "0"
      ),
    }));
    for (const kw of ["tools", "framework", "rule"]) {
      assert.ok(
        sparseProseRuns.some((r) => r.italic && r.text.toLowerCase().includes(kw)),
        `Expected '${kw}' italicized in Mode AI empty-decisions fallback; got ${JSON.stringify(sparseProseRuns)}`
      );
    }
    for (const safeWord of ["tanggal", "pelanggan", "tunggal", "massal", "Universitas Gadjah Mada"]) {
      assert.equal(
        sparseProseRuns.some((r) => r.italic && r.text.toLowerCase().includes(safeWord.toLowerCase())),
        false,
        `Safe/KBBI/ProperNoun word '${safeWord}' must remain upright; got ${JSON.stringify(sparseProseRuns)}`
      );
    }

    // Mode Standar on the exact same document must keep 0 EYD italics
    let emptySparseStdStats = null;
    await autoFixDocx(sparseRuleFile, skripsiRule, {
      mode: "standard",
      onStats: (s) => {
        emptySparseStdStats = s;
      },
    });
    assert.equal(emptySparseStdStats?.foreignItalicCount, 0, "Mode Standar must keep 0 EYD italics");

    // Predominantly English academic document with empty decisions: [] must NEVER italicize English technical nouns
    const enPaperZip = new JSZip();
    enPaperZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
    );
    enPaperZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    enPaperZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>1. INTRODUCTION</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>This study evaluates automated tools and validation framework components with rule verification for academic publishing across institutional repositories.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>The proposed system improves structural consistency and formatting accuracy for university manuscripts.</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>` +
        `</w:body></w:document>`
    );
    const enPaperFile = new File([await enPaperZip.generateAsync({ type: "nodebuffer" })], "en-paper.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    let enStats = null;
    await autoFixDocx(enPaperFile, FORMAT_PRESETS.find((r) => r.id === "ieee-conference") ?? skripsiRule, {
      mode: "ai",
      aiAnalysis: {
        documentLanguage: "en",
        detectedProperNouns: [],
        bab1StartIndex: 0,
        paragraphDecisions: [],
        roleSuggestions: [],
        editorialWarnings: [],
        source: "ai",
      },
      onStats: (s) => {
        enStats = s;
      },
    });
    assert.equal(enStats?.foreignItalicCount, 0, "English academic papers must NOT italicize English technical nouns");

    // Cover <w:sectPr> must sit ON "Tahun 2025", never on an earlier cover paragraph
    const yearPara = outPs.find((p) => getParaText(p) === "Tahun 2025");
    assert.ok(yearPara, "'Tahun 2025' missing in output");
    assert.ok(
      directChild(directChild(yearPara, "pPr"), "sectPr"),
      "Cover <w:sectPr> must be attached onto trailing cover line 'Tahun 2025' via documentMap.coverRange"
    );

    // INTISARI & DAFTAR ISI must stay CENTERED and must NOT receive duplicate pageBreakBefore after br=page / sectPr
    const intisariP = outPs.find((p) => getParaText(p) === "INTISARI");
    assert.ok(intisariP, "INTISARI paragraph missing");
    assert.equal(attrW(directChild(directChild(intisariP, "pPr"), "jc"), "val"), "center", "INTISARI must obey preset center alignment");
    assert.equal(
      directChild(directChild(intisariP, "pPr"), "pageBreakBefore"),
      null,
      "INTISARI preceded by cover sectPr must NOT get duplicate pageBreakBefore"
    );

    const daftarIsiP = outPs.find((p) => getParaText(p) === "DAFTAR ISI");
    assert.ok(daftarIsiP);
    assert.equal(attrW(directChild(directChild(daftarIsiP, "pPr"), "jc"), "val"), "center");
    assert.equal(
      directChild(directChild(daftarIsiP, "pPr"), "pageBreakBefore"),
      null,
      "DAFTAR ISI preceded by <w:br w:type='page'/> must NOT receive duplicate pageBreakBefore"
    );

    // DAFTAR PUSTAKA & LAMPIRAN wrongly marked "bibliography" + "left" by AI must remain Heading1 + center
    for (const protectedTitle of ["DAFTAR PUSTAKA", "LAMPIRAN"]) {
      const pEl = outPs.find((p) => getParaText(p) === protectedTitle);
      assert.ok(pEl, `Missing protected heading '${protectedTitle}'`);
      const pPr = directChild(pEl, "pPr");
      assert.equal(attrW(directChild(pPr, "pStyle"), "val"), "Heading1", `'${protectedTitle}' must stay Heading1`);
      assert.equal(attrW(directChild(pPr, "jc"), "val"), "center", `'${protectedTitle}' must stay centered`);
    }

    // Technical English terms italicized cleanly while KBBI words remain upright
    const techPara = outPs.find((p) => getParaText(p).includes("referensi e-book"));
    assert.ok(techPara, "Technical body paragraph missing");
    const techRuns = [];
    for (const r of directChildren(techPara, "r")) {
      const t = getParaText(r);
      if (!t) continue;
      const iEl = directChild(directChild(r, "rPr"), "i");
      techRuns.push({
        text: t,
        italic: Boolean(iEl && attrW(iEl, "val") !== "0" && attrW(iEl, "val") !== "false"),
      });
    }
    for (const term of ["tools", "framework", "equation", "e-book", "e-journal"]) {
      assert.ok(
        techRuns.some((r) => r.italic && r.text.toLowerCase().includes(term)),
        `Expected technical term '${term}' italicized; got ${JSON.stringify(techRuns)}`
      );
    }
    for (const kbbiWord of ["tanggal", "pelanggan", "tunggal", "massal"]) {
      assert.equal(
        techRuns.some((r) => r.italic && r.text.toLowerCase().includes(kbbiWord)),
        false,
        `KBBI word '${kbbiWord}' must NEVER be italicized`
      );
    }

    // 3. Regression check for Custom Template + Mode AI bugs:
    //    - HALAMAN PERSETUJUAN, HALAMAN PERSEMBAHAN, HALAMAN MOTTO, DAFTAR RUMUS, INTISARI retain Heading1 + center + keepNext even if AI says body/left
    //    - Bibliography sub-labels (PUSTAKA BUKU, PUSTAKA ELEKTRONIK) & Reference style after DAFTAR PUSTAKA never promoted to Heading1 / pageBreakBefore
    //    - word/styles.xml Normal reflects extracted template line=480, after=0, firstLine=720
    const tplAiZip = new JSZip();
    tplAiZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    tplAiZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    tplAiZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}">` +
        `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:ind w:firstLine="720"/><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/><w:spacing w:line="480" w:lineRule="auto" w:after="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Reference"><w:name w:val="Reference"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="120"/><w:ind w:left="425" w:hanging="425"/></w:pPr><w:rPr><w:b w:val="0"/></w:rPr></w:style>` +
        `</w:styles>`
    );
    tplAiZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>SKRIPSI TEMPLATE UJI</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Tahun 2025</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HALAMAN PENGESAHAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Disetujui Pembimbing I</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HALAMAN PERSETUJUAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Disetujui Dewan Penguji</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HALAMAN PERNYATAAN KEASLIAN SKRIPSI</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HALAMAN PERSEMBAHAN</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>HALAMAN MOTTO</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR RUMUS</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t xml:space="preserve">HALAMAN MOTTO\tvii</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t xml:space="preserve">LAMPIRAN\t12</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Paragraf isi utama membahas metode penelitian ilmiah yang mengikuti aturan template ganda dua spasi.</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Reference"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>PUSTAKA BUKU</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Reference"/></w:pPr><w:r><w:t>Lamport, L. (1994). LaTeX Guide.</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Reference"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>PUSTAKA ELEKTRONIK</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Reference"/></w:pPr><w:r><w:t>Utami, E. (2020). Semantic Docs. https://example.org/doc</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
        `</w:body></w:document>`
    );
    const tplAiFile = new File([await tplAiZip.generateAsync({ type: "nodebuffer" })], "template-revisi-ai.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const extractedCustom = await extractRuleFromTemplate(tplAiFile, { autoCorrectStructure: true });
    assert.equal(extractedCustom.rule.lineSpacing, 2);
    assert.equal(extractedCustom.rule.spaceAfterPt, 0);
    assert.equal(extractedCustom.rule.firstLineIndentCm, 1.27);

    const mockCustomAi = {
      documentLanguage: "id",
      detectedProperNouns: [],
      bab1StartIndex: 13,
      modelUsed: "gemini-3.5-flash-lite",
      source: "ai",
      documentMap: {
        documentLanguage: "id",
        coverRange: [0, 1],
        frontMatterRange: [2, 12],
        tocRange: [10, 12],
        bab1StartIndex: 13,
        bibliographyHeadingIndex: 15,
        appendixHeadingIndex: 20,
        chapterIndices: [10, 13, 15, 20],
        detectedProperNouns: [],
      },
      paragraphDecisions: [
        // Deliberate AI mistakes: downgrade front-matter headings to body/front_matter_body + left
        { index: 4, role: "body", alignment: "left", italicTerms: [] },
        { index: 6, role: "front_matter_body", alignment: "left", italicTerms: [] },
        { index: 7, role: "body", alignment: "left", italicTerms: [] },
        { index: 8, role: "body", alignment: "left", italicTerms: [] },
        { index: 9, role: "body", alignment: "left", italicTerms: [] },
        // Deliberate AI mistakes inside DAFTAR PUSTAKA: promote PUSTAKA BUKU & PUSTAKA ELEKTRONIK to Heading1 + pageBreakBefore
        { index: 16, role: "heading1", pageBreakBefore: true, alignment: "center", italicTerms: [] },
        { index: 18, role: "heading1", pageBreakBefore: true, alignment: "center", italicTerms: [] },
      ],
      roleSuggestions: [],
    };
    const fixedTplAiBlob = await autoFixDocx(tplAiFile, extractedCustom.rule, {
      mode: "ai",
      aiAnalysis: mockCustomAi,
    });
    const fixedTplAiZip = await JSZip.loadAsync(await fixedTplAiBlob.arrayBuffer());
    const fixedTplAiDoc = parser.parseFromString(
      await fixedTplAiZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const fixedTplAiStyles = parser.parseFromString(
      await fixedTplAiZip.file("word/styles.xml").async("text"),
      "application/xml"
    );
    const tplAiPs = Array.from(fixedTplAiDoc.getElementsByTagNameNS(W_NS, "p"));

    for (const tocNeedle of ["HALAMAN MOTTO", "LAMPIRAN"]) {
      const tocEl = tplAiPs.find((p) => {
        const txt = getParaText(p);
        return txt.includes(tocNeedle) && /(vii|12)$/.test(txt);
      });
      assert.ok(tocEl, `TOC entry for '${tocNeedle}' missing`);
      assert.equal(
        attrW(directChild(directChild(tocEl, "pPr"), "pStyle"), "val"),
        "TOC1",
        `TOC entry '${tocNeedle}' must stay TOC1 and NEVER become Heading1`
      );
    }

    for (const fmTitle of [
      "HALAMAN PENGESAHAN",
      "HALAMAN PERSETUJUAN",
      "HALAMAN PERNYATAAN KEASLIAN SKRIPSI",
      "HALAMAN PERSEMBAHAN",
      "HALAMAN MOTTO",
      "DAFTAR RUMUS",
      "DAFTAR ISI",
      "LAMPIRAN",
    ]) {
      const pEl = tplAiPs.find((p) => getParaText(p) === fmTitle);
      assert.ok(pEl, `Front-matter/section title '${fmTitle}' missing`);
      const pPr = directChild(pEl, "pPr");
      assert.equal(attrW(directChild(pPr, "pStyle"), "val"), "Heading1", `'${fmTitle}' must retain Heading1 even if AI returns body`);
      assert.equal(attrW(directChild(pPr, "jc"), "val"), "center", `'${fmTitle}' must stay centered`);
      assert.ok(directChild(pPr, "keepNext"), `'${fmTitle}' must keep keepNext`);
    }

    for (const bibSub of ["PUSTAKA BUKU", "PUSTAKA ELEKTRONIK"]) {
      const pEl = tplAiPs.find((p) => getParaText(p) === bibSub);
      assert.ok(pEl, `Bibliography sub-label '${bibSub}' missing`);
      const pPr = directChild(pEl, "pPr");
      assert.notEqual(attrW(directChild(pPr, "pStyle"), "val"), "Heading1", `'${bibSub}' must NEVER be promoted to Heading1`);
      assert.equal(directChild(pPr, "pageBreakBefore"), null, `'${bibSub}' must NEVER receive pageBreakBefore`);
      assert.equal(attrW(directChild(pPr, "jc"), "val"), "left", `'${bibSub}' must stay left-aligned inline`);
    }

    const tplAiStyleList = Array.from(fixedTplAiStyles.getElementsByTagNameNS(W_NS, "style"));
    const tplAiNormal = tplAiStyleList.find((s) => attrW(s, "styleId") === "Normal");
    const tplAiH1 = tplAiStyleList.find((s) => attrW(s, "styleId") === "Heading1");
    assert.equal(attrW(directChild(directChild(tplAiNormal, "pPr"), "spacing"), "line"), "480", "Normal style must store extracted line=480");
    assert.equal(attrW(directChild(directChild(tplAiNormal, "pPr"), "spacing"), "after"), "0", "Normal style must store extracted after=0");
    assert.equal(attrW(directChild(directChild(tplAiNormal, "pPr"), "ind"), "firstLine"), "720", "Normal style must store extracted firstLine=720");
    assert.equal(attrW(directChild(directChild(tplAiH1, "pPr"), "spacing"), "line"), "480", "Heading1 style must store extracted line=480");
    assert.equal(attrW(directChild(directChild(tplAiH1, "pPr"), "spacing"), "after"), "0", "Heading1 style must store extracted after=0");
  } finally {
    modelCooldownUntil.clear();
    globalThis.fetch = origFetch;
    if (prevApiKey === undefined) delete process.env.GEMINI_API_KEY;
    else process.env.GEMINI_API_KEY = prevApiKey;
    if (prevApiKeys === undefined) delete process.env.GEMINI_API_KEYS;
    else process.env.GEMINI_API_KEYS = prevApiKeys;
    if (prevModel === undefined) delete process.env.GEMINI_MODEL;
    else process.env.GEMINI_MODEL = prevModel;
    if (prevTier === undefined) delete process.env.GEMINI_API_TIER;
    else process.env.GEMINI_API_TIER = prevTier;
    if (prevStructuralModel === undefined) delete process.env.GEMINI_STRUCTURAL_MODEL;
    else process.env.GEMINI_STRUCTURAL_MODEL = prevStructuralModel;
    if (prevBatchModel === undefined) delete process.env.GEMINI_BATCH_MODEL;
    else process.env.GEMINI_BATCH_MODEL = prevBatchModel;
  }
}

async function verifyUniversalArchetypesAndSelfHealing() {
  const DOCX_MIME =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

  // Check sanitizer support for textPatches + suggestedAction
  const sanitizedUniversal = sanitizeRawAiResponse(
    {
      documentLanguage: "en",
      detectedProperNouns: [],
      bab1StartIndex: 1,
      paragraphDecisions: [
        {
          index: 2,
          textPatches: [
            { find: "algortihm", replace: "algorithm", reason: "English typo" },
            { find: "entire rewritten sentence more than six words long", replace: "blocked" },
          ],
          italicTerms: ["framework", "tools", "clustering", "in situ"],
        },
      ],
      editorialWarnings: [
        {
          index: 3,
          category: "draft_note",
          snippet: "TODO: lengkapi tabel",
          issue: "Draft note left in manuscript",
          suggestion: "Delete draft paragraph",
          suggestedAction: "delete_paragraph",
        },
      ],
    },
    new Set([1, 2, 3]),
    new Map([
      [2, "We evaluate clustering with algortihm frameworks and tools evaluated in situ."],
      [3, "TODO: lengkapi tabel hasil pengujian."],
    ])
  );
  assert.equal(sanitizedUniversal.paragraphDecisions[0].textPatches?.length, 1);
  assert.equal(sanitizedUniversal.paragraphDecisions[0].textPatches?.[0].replace, "algorithm");
  assert.deepEqual(
    sanitizedUniversal.paragraphDecisions[0].italicTerms,
    ["in situ"],
    "English document sanitizer must reject English words and allow only Latin academic terms"
  );
  assert.equal(
    sanitizedUniversal.editorialWarnings?.[0].suggestedAction,
    "delete_paragraph"
  );

  // Archetype 1: Indonesian Skripsi / Custom Template + Footnote Protection + textPatches
  const idSkripsiZip = new JSZip();
  idSkripsiZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  idSkripsiZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  idSkripsiZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:ind w:firstLine="720"/><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
  );
  idSkripsiZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:pPr><w:jc w:val="center"/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/><w:titlePg/></w:sectPr></w:pPr><w:r><w:t>SKRIPSI UNIVERSITAS</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>KATA PENGANTAR</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t xml:space="preserve">Penelitian ini memakai algortima clustering untuk menyusun </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">dashboard monitoring</w:t></w:r><w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r><w:r><w:t xml:space="preserve"> di instansi.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="2268" w:right="2268" w:bottom="1701" w:left="1701"/></w:sectPr>` +
      `</w:body></w:document>`
  );
  const idSkripsiFile = new File([await idSkripsiZip.generateAsync({ type: "nodebuffer" })], "skripsi-universal.docx", { type: DOCX_MIME });
  const idSkripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
  const fixedIdSkripsiBlob = await autoFixDocx(idSkripsiFile, idSkripsiRule, {
    mode: "ai",
    aiAnalysis: {
      documentLanguage: "id",
      detectedProperNouns: [],
      bab1StartIndex: 2,
      roleSuggestions: [],
      source: "ai",
      paragraphDecisions: [
        {
          index: 3,
          textPatches: [{ find: "algortima", replace: "algoritma", reason: "Perbaiki typo" }],
          italicTerms: ["dashboard monitoring", "clustering"],
        },
      ],
    },
  });
  const fixedIdSkripsiDoc = parser.parseFromString(
    await (await JSZip.loadAsync(await fixedIdSkripsiBlob.arrayBuffer())).file("word/document.xml").async("text"),
    "application/xml"
  );
  const idBodyP = Array.from(fixedIdSkripsiDoc.getElementsByTagNameNS(W_NS, "p")).find((p) =>
    getParaText(p).includes("clustering")
  );
  assert.ok(idBodyP, "Indonesian body paragraph missing");
  assert.ok(getParaText(idBodyP).includes("algoritma clustering"), "textPatches must fix Indonesian typo cleanly");
  assert.equal(idBodyP.getElementsByTagNameNS(W_NS, "footnoteReference").length, 1, "FootnoteReference marker must remain preserved alongside textPatches");
  assert.ok(
    Array.from(fixedIdSkripsiDoc.getElementsByTagNameNS(W_NS, "sectPr")).some(
      (sp) => attrW(directChild(sp, "pgSz"), "orient") === "landscape"
    ),
    "Landscape section preserved"
  );

  // Archetype 2: English ACM/IEEE Journal (2 columns, left-aligned headings, NO Roman front-matter, NO English word italics, Latin "in situ" allowed, English typo patch)
  const acmRule = FORMAT_PRESETS.find((r) => r.id === "acm-sigconf");
  const enJournalZip = new JSZip();
  enJournalZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  enJournalZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  enJournalZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
  );
  enJournalZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>ABSTRACT</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>This study introduces a scalable clustering pipeline across distributed clusters without losing latency guarantees in real-time deployments.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>1. INTRODUCTION</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Our algortihm integrates dashboard tools and framework modules evaluated in situ across multiple benchmark datasets.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Dataset Preparation</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>REFERENCES</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>[1] Smith, J. (2022). Distributed Systems.</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1080" w:right="1080" w:bottom="1440" w:left="1080"/><w:cols w:num="2" w:space="470"/></w:sectPr>` +
      `</w:body></w:document>`
  );
  const enJournalFile = new File([await enJournalZip.generateAsync({ type: "nodebuffer" })], "acm-english.docx", { type: DOCX_MIME });
  const fixedEnJournalBlob = await autoFixDocx(enJournalFile, acmRule, {
    mode: "ai",
    aiAnalysis: {
      documentLanguage: "en",
      detectedProperNouns: [],
      bab1StartIndex: 2,
      roleSuggestions: [],
      source: "ai",
      paragraphDecisions: [
        // Deliberate adversarial center alignment & English technical italic terms
        { index: 0, role: "front_matter_title", alignment: "center", pageBreakBefore: true, italicTerms: [] },
        { index: 2, role: "heading1", alignment: "center", pageBreakBefore: true, italicTerms: [] },
        {
          index: 3,
          role: "body",
          textPatches: [{ find: "algortihm", replace: "algorithm", reason: "Fix English spelling" }],
          italicTerms: ["framework", "tools", "dashboard", "in situ"],
        },
        { index: 4, role: "body", alignment: "center", italicTerms: [] }, // H2 originally Heading2 must stay Heading2
        { index: 5, role: "heading1", alignment: "center", pageBreakBefore: true, italicTerms: [] },
      ],
    },
  });
  const fixedEnJournalDoc = parser.parseFromString(
    await (await JSZip.loadAsync(await fixedEnJournalBlob.arrayBuffer())).file("word/document.xml").async("text"),
    "application/xml"
  );
  const enJournalPs = Array.from(fixedEnJournalDoc.getElementsByTagNameNS(W_NS, "p"));
  const enSectPrs = Array.from(fixedEnJournalDoc.getElementsByTagNameNS(W_NS, "sectPr"));
  const lastEnSect = enSectPrs[enSectPrs.length - 1];
  assert.equal(attrW(directChild(lastEnSect, "cols"), "num"), "2", "ACM/IEEE 2-column <w:cols w:num='2'/> must remain intact");
  assert.equal(
    enSectPrs.some((sp) => attrW(directChild(sp, "pgNumType"), "fmt") === "lowerRoman"),
    false,
    "Single-section English journal must NEVER get lowerRoman page numbering"
  );
  for (const hTxt of ["ABSTRACT", "1. INTRODUCTION", "REFERENCES"]) {
    const hEl = enJournalPs.find((p) => getParaText(p) === hTxt);
    assert.ok(hEl, `Missing English journal heading ${hTxt}`);
    const pPr = directChild(hEl, "pPr");
    assert.equal(attrW(directChild(pPr, "jc"), "val"), "left", `Left-aligned journal heading '${hTxt}' must NOT be forced to center`);
    assert.equal(directChild(pPr, "pageBreakBefore"), null, `Single-section journal heading '${hTxt}' must NOT get forced pageBreakBefore`);
  }
  const enSubH2 = enJournalPs.find((p) => getParaText(p) === "Dataset Preparation");
  assert.equal(attrW(directChild(directChild(enSubH2, "pPr"), "pStyle"), "val"), "Heading2", "Original short Heading2 must be preserved even when AI misclassified as body");
  const enBody3 = enJournalPs.find((p) => getParaText(p).includes("algorithm integrates"));
  assert.ok(enBody3, "English typo textPatch 'algortihm' -> 'algorithm' must apply cleanly");
  const enRunStates = directChildren(enBody3, "r").map((r) => ({
    t: getParaText(r),
    italic: Boolean(directChild(directChild(r, "rPr"), "i") && attrW(directChild(directChild(r, "rPr"), "i"), "val") !== "0"),
  }));
  assert.equal(enRunStates.some((rs) => rs.italic && /framework|tools|dashboard/i.test(rs.t)), false, "English technical words must NEVER be italicized in an English manuscript");
  assert.ok(enRunStates.some((rs) => rs.italic && /in situ/i.test(rs.t)), "Genuine Latin phrase 'in situ' may still be italicized cleanly");

  // Archetype 3: Messy Magang / Internship Report with "delete_paragraph" migrating <w:sectPr>
  const sectMigrateZip = new JSZip();
  sectMigrateZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  sectMigrateZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  sectMigrateZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
  );
  sectMigrateZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>Laporan kegiatan magang minggu keempat telah selesai disusun.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr><w:r><w:t>TODO: lengkapi tabel pengujian sebelum dikumpulkan.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Bab penutup membahas saran tindak lanjut.</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
      `</w:body></w:document>`
  );
  const sectMigrateBlob = new Blob([await sectMigrateZip.generateAsync({ type: "nodebuffer" })], { type: DOCX_MIME });
  const afterDeleteMigration = await applySurgicalEdit(sectMigrateBlob, {
    paragraphIndex: 1,
    action: "delete_paragraph",
  });
  const migratedDoc = parser.parseFromString(
    await (await JSZip.loadAsync(Buffer.from(await afterDeleteMigration.arrayBuffer()))).file("word/document.xml").async("text"),
    "application/xml"
  );
  const migratedPs = directChildren(migratedDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
  assert.equal(migratedPs.length, 2, "delete_paragraph must remove the target TODO paragraph");
  assert.equal(getParaText(migratedPs[0]).includes("Laporan kegiatan magang"), true);
  assert.equal(getParaText(migratedPs[1]).includes("Bab penutup"), true);
  const migratedSect = directChild(directChild(migratedPs[0], "pPr"), "sectPr");
  assert.ok(migratedSect, "Preceding paragraph must inherit <w:sectPr> after deleting paragraph carrying sectPr");
  assert.equal(attrW(directChild(migratedSect, "pgSz"), "orient"), "landscape", "Migrated <w:sectPr> must keep landscape orientation");
  const migratedP0Tags = directChild(migratedPs[0], "pPr").childNodes.filter((n) => n.nodeType === 1).map((n) => n.localName);
  assert.equal(migratedP0Tags[migratedP0Tags.length - 1], "sectPr", "<w:sectPr> must sit at the end of <w:pPr> per PPR_SEQUENCE");

  // Archetype 4: Arbitrary Custom Bibliography Sub-Categories (NO hardcoded keywords)
  const customBibZip = new JSZip();
  customBibZip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
  );
  customBibZip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  );
  customBibZip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
  );
  customBibZip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Isi penelitian mengacu pada berbagai sumber ilmiah terkini.</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>` +
      `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>JURNAL INTERNASIONAL</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Doe, J. (2023). Universal Formats. Science Press.</w:t></w:r></w:p>` +
      `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>SUMBER INTERNET</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>W3C. (2024). Open XML Guide. https://www.w3.org/guide</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
      `</w:body></w:document>`
  );
  const customBibFile = new File([await customBibZip.generateAsync({ type: "nodebuffer" })], "custom-bib-categories.docx", { type: DOCX_MIME });
  const fixedCustomBibBlob = await autoFixDocx(customBibFile, idSkripsiRule, {
    mode: "ai",
    aiAnalysis: {
      documentLanguage: "id",
      detectedProperNouns: [],
      bab1StartIndex: 0,
      roleSuggestions: [],
      source: "ai",
      paragraphDecisions: [
        { index: 3, role: "heading1", pageBreakBefore: true, alignment: "center", italicTerms: [] },
        { index: 5, role: "heading1", pageBreakBefore: true, alignment: "center", italicTerms: [] },
      ],
    },
  });
  const fixedCustomBibDoc = parser.parseFromString(
    await (await JSZip.loadAsync(await fixedCustomBibBlob.arrayBuffer())).file("word/document.xml").async("text"),
    "application/xml"
  );
  const customBibPs = Array.from(fixedCustomBibDoc.getElementsByTagNameNS(W_NS, "p"));
  for (const arbitraryCat of ["JURNAL INTERNASIONAL", "SUMBER INTERNET"]) {
    const pEl = customBibPs.find((p) => getParaText(p) === arbitraryCat);
    assert.ok(pEl, `Custom bib category '${arbitraryCat}' missing`);
    const pPr = directChild(pEl, "pPr");
    assert.notEqual(attrW(directChild(pPr, "pStyle"), "val"), "Heading1", `'${arbitraryCat}' must NEVER become Heading1`);
    assert.equal(directChild(pPr, "pageBreakBefore"), null, `'${arbitraryCat}' must NEVER get pageBreakBefore`);
    assert.equal(attrW(directChild(pPr, "jc"), "val"), "left");
  }

  // Direct test of verifyAndHealDocxXml self-healing XML verifier
  const healDoc = parser.parseFromString(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
      `<w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/></w:pPr><w:r><w:t>ONLINE ARCHIVES</w:t></w:r></w:p>` +
      `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgNumType w:fmt="lowerRoman"/></w:sectPr>` +
      `</w:body></w:document>`,
    "application/xml"
  );
  const healStyles = parser.parseFromString(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360"/><w:ind w:firstLine="0"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:sz w:val="28"/></w:rPr></w:style></w:styles>`,
    "application/xml"
  );
  verifyAndHealDocxXml(healDoc, healStyles, acmRule, { autoCorrect: true, mode: "ai" });
  const healedArchiveP = Array.from(healDoc.getElementsByTagNameNS(W_NS, "p"))[1];
  const healedPPr = directChild(healedArchiveP, "pPr");
  assert.notEqual(attrW(directChild(healedPPr, "pStyle"), "val"), "Heading1", "verifyAndHealDocxXml must heal Heading1 inside bibliography zone");
  assert.equal(directChild(healedPPr, "pageBreakBefore"), null, "verifyAndHealDocxXml must heal pageBreakBefore inside bibliography zone");
  const healedSect = Array.from(healDoc.getElementsByTagNameNS(W_NS, "sectPr"))[0];
  assert.equal(attrW(directChild(healedSect, "cols"), "num"), "2", "verifyAndHealDocxXml must ensure <w:cols w:num='2'/> for 2-column preset");
  assert.equal(attrW(directChild(healedSect, "pgNumType"), "fmt"), "decimal", "verifyAndHealDocxXml must heal lowerRoman to decimal on single-section article");
  const healedH1 = Array.from(healStyles.getElementsByTagNameNS(W_NS, "style")).find((s) => attrW(s, "styleId") === "Heading1");
  assert.equal(attrW(directChild(directChild(healedH1, "pPr"), "jc"), "val"), "left", "verifyAndHealDocxXml must enforce left Heading1 alignment from acm-sigconf");

  // --- Adaptive Batching (300 paras -> <=6 batches + RPM pacing) + 429 Quota Wall Stop + Status Pill Tests ---
  {
    const longZip = new JSZip();
    longZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
    );
    longZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    const longParts = [
      `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>ANALISIS SKALA BESAR</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>KATA PENGANTAR</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`,
    ];
    for (let i = 0; i < 405; i++) {
      longParts.push(
        `<w:p><w:r><w:t>Paragraf isi ke-${i + 1} menggunakan tools dan framework akademik yang terukur.</w:t></w:r></w:p>`
      );
    }
    longParts.push(`<w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>`);
    longZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${longParts.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`
    );
    const longFile = new File([await longZip.generateAsync({ type: "nodebuffer" })], "long-410.docx", { type: DOCX_MIME });
    const longBlocks = await classifyDocxBlocksForAnalysis(longFile, idSkripsiRule);

    const prevFetchLong = globalThis.fetch;
    try {
      // Case A: 410 prose paragraphs on gemini-3.5-flash-lite -> 5 Pass 2 batches (<=90 each) + >=2000ms RPM pacing
      const pass2Lengths = [];
      const pass2Starts = [];
      globalThis.fetch = async (_url, init) => {
        const body = JSON.parse(String(init?.body ?? "{}"));
        if (body.mode === "pass1-map") {
          return new Response(
            JSON.stringify({
              documentMap: {
                documentLanguage: "id",
                coverRange: [0, 1],
                frontMatterRange: [2, 3],
                tocRange: [3, 3],
                bab1StartIndex: 4,
                bibliographyHeadingIndex: 410,
                appendixHeadingIndex: null,
                chapterIndices: [2, 3, 4, 410],
                detectedProperNouns: [],
              },
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        }
        pass2Starts.push(Date.now());
        pass2Lengths.push(body.paragraphs.length);
        return new Response(
          JSON.stringify({
            documentLanguage: "id",
            detectedProperNouns: [],
            bab1StartIndex: 4,
            paragraphDecisions: [],
            editorialWarnings: [],
            requestedModel: "gemini-3.5-flash-lite",
            modelUsed: "gemini-3.5-flash-lite",
            winningModel: "gemini-3.5-flash-lite",
            fallbackOccurred: false,
            source: "ai",
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const res300 = await analyzeDocumentWithAi(longFile, longBlocks, undefined, idSkripsiRule);
      assert.ok(
        pass2Lengths.length >= 10 && pass2Lengths.length <= 12,
        `410-paragraph doc on gemini-3.5-flash-lite must split into 10-12 recall-safe Pass 2 batches (got ${pass2Lengths.length}: ${JSON.stringify(pass2Lengths)})`
      );
      assert.equal(Math.max(...pass2Lengths) <= 38, true, `Each -lite batch must be <=38 paragraphs; got ${JSON.stringify(pass2Lengths)}`);
      assert.equal(res300.batchesCompleted, pass2Lengths.length);
      assert.equal(res300.batchesTotal, pass2Lengths.length);
      assert.ok(
        pass2Starts[1] - pass2Starts[0] >= 1900,
        `Large multi-batch doc (>=5 batches) must pace >=2000ms between Pass 2 batches; got ${pass2Starts[1] - pass2Starts[0]}ms`
      );

      // Case B: Persistent All-models 429 Quota Wall on Batch 2 MUST stop remaining Pass 2 batches after max cooldowns and keep documentMap
      let wallPass2Calls = 0;
      globalThis.fetch = async (_url, init) => {
        const body = JSON.parse(String(init?.body ?? "{}"));
        if (body.mode === "pass1-map") {
          return new Response(
            JSON.stringify({
              documentMap: {
                documentLanguage: "id",
                coverRange: [0, 1],
                frontMatterRange: [2, 3],
                tocRange: [3, 3],
                bab1StartIndex: 4,
                bibliographyHeadingIndex: 410,
                appendixHeadingIndex: null,
                chapterIndices: [2, 3, 4, 410],
                detectedProperNouns: [],
              },
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        }
        wallPass2Calls++;
        if (wallPass2Calls === 1) {
          return new Response(
            JSON.stringify({
              documentLanguage: "id",
              detectedProperNouns: [],
              bab1StartIndex: 4,
              paragraphDecisions: [{ index: 4, role: "heading1" }],
              editorialWarnings: [],
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        }
        return new Response(
          JSON.stringify({
            error: "AI_UPSTREAM_ERROR",
            status: 429,
            reason: "gemini-3.5-flash-lite: 429 (kuota)",
            requestedModel: "gemini-3.5-flash-lite",
            exhaustedModels: ["gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-3.7-flash"],
          }),
          { status: 429, headers: { "Content-Type": "application/json" } }
        );
      };

      const resQuotaWall = await analyzeDocumentWithAi(longFile, longBlocks, undefined, idSkripsiRule, { cooldownMs: 25 });
      // Batch 1 ok (1) + Batch 2 initial (1) + 2 cooldown retries (2) = 4 calls total; Batches 3..5 never touched
      assert.equal(wallPass2Calls, 4, `Persistent 429 Quota Wall must retry max 2 cooldowns then stop before remaining batches; got ${wallPass2Calls}`);
      assert.equal(resQuotaWall.source, "ai", "Quota wall with Pass 1 documentMap must preserve source='ai'");
      assert.ok(resQuotaWall.documentMap, "Quota wall result must retain Pass 1 documentMap");
      assert.equal(resQuotaWall.batchesCompleted, 1);
      assert.equal(resQuotaWall.batchesTotal, pass2Lengths.length);

      // Even 0/N Pass 2 batches completed must stay source='ai' when Pass 1 documentMap succeeded and apply EYD/structure
      let zeroBatchPass2Calls = 0;
      globalThis.fetch = async (_url, init) => {
        const body = JSON.parse(String(init?.body ?? "{}"));
        if (body.mode === "pass1-map") {
          return new Response(
            JSON.stringify({
              documentMap: {
                documentLanguage: "id",
                coverRange: [0, 1],
                frontMatterRange: [2, 3],
                tocRange: [3, 3],
                bab1StartIndex: 4,
                bibliographyHeadingIndex: 410,
                appendixHeadingIndex: null,
                chapterIndices: [2, 3, 4, 410],
                detectedProperNouns: [],
              },
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        }
        zeroBatchPass2Calls++;
        return new Response(
          JSON.stringify({
            error: "AI_UPSTREAM_ERROR",
            status: 429,
            reason: "gemini-3.5-flash-lite: 429 (kuota)",
            exhaustedModels: ["gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-3.7-flash"],
          }),
          { status: 429, headers: { "Content-Type": "application/json" } }
        );
      };
      const resZeroWall = await analyzeDocumentWithAi(longFile, longBlocks, undefined, idSkripsiRule, { cooldownMs: 25 });
      assert.equal(zeroBatchPass2Calls, 3, "0/N Persistent Quota Wall stops cleanly after Batch 1 + 2 cooldown retries");
      assert.equal(resZeroWall.source, "ai");
      assert.ok(resZeroWall.documentMap);
      let zeroWallStats = null;
      await autoFixDocx(longFile, idSkripsiRule, {
        mode: "ai",
        aiAnalysis: resZeroWall,
        onStats: (s) => {
          zeroWallStats = s;
        },
      });
      assert.ok((zeroWallStats?.headingStructureCount ?? 0) >= 3, "documentMap + rules must still format structure after 0/N quota stop");
      assert.ok((zeroWallStats?.appliedItalicCount ?? 0) >= 2, "Curated Indonesian EYD must still italicize foreign terms after quota stop");
    } finally {
      globalThis.fetch = prevFetchLong;
    }

    // Case C: buildAiStatusPillSummary must NEVER show redundant 'fallback dari <same-model>'
    const sameModel429Pill = buildAiStatusPillSummary({
      source: "ai",
      requestedModel: "gemini-3.5-flash-lite",
      modelUsed: "gemini-3.5-flash-lite",
      winningModel: "gemini-3.5-flash-lite",
      fallbackOccurred: true,
      fallbackReason: "gemini-3.5-flash-lite: 429 (kuota)",
      batchesCompleted: 1,
      batchesTotal: 5,
      stats: {
        headingStructureCount: 8,
        pageBreakCount: 4,
        numberingFixCount: 0,
        typoFixedCount: 2,
        foreignItalicCount: 5,
        appliedItalicCount: 5,
      },
      editorialWarnings: [],
    });
    assert.equal(
      sameModel429Pill.label.includes("fallback dari"),
      false,
      `Status badge must NEVER say 'fallback dari' when modelUsed === requestedModel; got: ${sameModel429Pill.label}`
    );
    assert.ok(
      sameModel429Pill.label.includes("Mode AI Aktif (gemini-3.5-flash-lite · sebagian batch kena limit 429)"),
      `Expected concise 429 partial label; got: ${sameModel429Pill.label}`
    );
    assert.ok(sameModel429Pill.label.includes("1/5 batch berhasil"));
    assert.equal(sameModel429Pill.tone, "fallback");

    const sameModel503Pill = buildAiStatusPillSummary({
      source: "ai",
      requestedModel: "Gemini-3.5-Flash-Lite",
      modelUsed: "gemini-3.5-flash-lite",
      fallbackOccurred: true,
      fallbackReason: "gemini-3.5-flash-lite: 503 (padat)",
      batchesCompleted: 2,
      batchesTotal: 4,
      stats: { headingStructureCount: 3, pageBreakCount: 2, numberingFixCount: 0 },
      editorialWarnings: [],
    });
    assert.equal(sameModel503Pill.label.includes("fallback dari"), false);
    assert.ok(sameModel503Pill.label.includes("sebagian batch server padat"));

    const fullRecovery503Pill = buildAiStatusPillSummary({
      source: "ai",
      requestedModel: "gemini-3.5-flash-lite",
      modelUsed: "gemini-3.5-flash-lite",
      fallbackOccurred: false,
      fallbackReason: "gemini-3.5-flash-lite: 503 (padat)",
      batchesCompleted: 6,
      batchesTotal: 6,
      stats: { headingStructureCount: 8, pageBreakCount: 4, numberingFixCount: 0 },
      editorialWarnings: [],
    });
    assert.equal(
      fullRecovery503Pill.label.includes("sebagian batch server padat"),
      false,
      `Must NEVER say 'sebagian batch server padat' when all 6/6 batches completed; got ${fullRecovery503Pill.label}`
    );

    const switchedModelPill = buildAiStatusPillSummary({
      source: "ai",
      requestedModel: "gemini-3.7-flash",
      modelUsed: "gemini-3.5-flash-lite",
      winningModel: "gemini-3.5-flash-lite",
      fallbackOccurred: true,
      fallbackReason: "gemini-3.7-flash: 429 (kuota)",
      batchesCompleted: 5,
      batchesTotal: 5,
      stats: { headingStructureCount: 4, pageBreakCount: 2, numberingFixCount: 0 },
      editorialWarnings: [],
    });
    assert.ok(
      switchedModelPill.label.includes("gemini-3.5-flash-lite · fallback dari gemini-3.7-flash: gemini-3.7-flash: 429 (kuota)"),
      `Real model fallback must still explain 'fallback dari <requestedModel>'; got: ${switchedModelPill.label}`
    );

    // Case D: batchesCompleted === 0 MUST NOT say 'Mode AI Aktif (... sebagian batch kena limit 429)' or '0/N batch berhasil'
    const zeroBatch429Pill = buildAiStatusPillSummary({
      source: "ai",
      requestedModel: "gemini-3.5-flash-lite",
      modelUsed: "gemini-3.5-flash-lite",
      winningModel: "gemini-3.5-flash-lite",
      fallbackOccurred: true,
      fallbackReason: "gemini-3.5-flash-lite: 429 (kuota)",
      batchesCompleted: 0,
      batchesTotal: 5,
      stats: {
        headingStructureCount: 8,
        pageBreakCount: 4,
        numberingFixCount: 0,
        typoFixedCount: 0,
        foreignItalicCount: 7,
        appliedItalicCount: 7,
      },
      editorialWarnings: [],
    });
    assert.equal(zeroBatch429Pill.tone, "fallback");
    assert.ok(
      zeroBatch429Pill.label.includes("Kuota AI habis (429) · diproses dengan aturan lokal & EYD"),
      `0/N quota pill must show honest 429 notice; got: ${zeroBatch429Pill.label}`
    );
    assert.equal(zeroBatch429Pill.label.includes("Mode AI Aktif"), false);
    assert.equal(zeroBatch429Pill.label.includes("sebagian batch kena limit 429"), false);
    assert.equal(zeroBatch429Pill.label.includes("0/5 batch berhasil"), false);
    assert.ok(zeroBatch429Pill.label.includes("8 heading/struktur · 4 page-break · 0 typo diperbaiki · 7 istilah asing EYD"));

    // 'sebagian batch kena limit 429' only appears when 0 < batchesCompleted < batchesTotal
    const completedWithReasonPill = buildAiStatusPillSummary({
      source: "ai",
      requestedModel: "gemini-3.5-flash-lite",
      modelUsed: "gemini-3.5-flash-lite",
      fallbackOccurred: false,
      fallbackReason: "gemini-3.5-flash-lite: 429 (kuota)",
      batchesCompleted: 5,
      batchesTotal: 5,
      stats: { headingStructureCount: 4, pageBreakCount: 2, numberingFixCount: 0 },
      editorialWarnings: [],
    });
    assert.equal(
      completedWithReasonPill.label.includes("sebagian batch kena limit 429"),
      false,
      "Must NEVER show 'sebagian batch kena limit 429' when all batches completed"
    );

    // Case E: Multi-API-Key Rotation (GEMINI_API_KEYS + GEMINI_API_KEY dedup, 429 failover -> Key #2 on -lite, secret redaction)
    const prevKeyEnv = process.env.GEMINI_API_KEY;
    const prevKeysEnv = process.env.GEMINI_API_KEYS;
    const prevModelEnv = process.env.GEMINI_MODEL;
    const prevTierEnv = process.env.GEMINI_API_TIER;
    const prevStructuralEnv = process.env.GEMINI_STRUCTURAL_MODEL;
    const prevBatchEnv = process.env.GEMINI_BATCH_MODEL;
    const prevUseVertexEnv = process.env.GEMINI_USE_VERTEX;
    const prevFetchKeys = globalThis.fetch;
    try {
      process.env.GEMINI_API_KEYS = "AIzaTestSecretKeyOne11111, AIzaTestSecretKeyTwo22222 ";
      process.env.GEMINI_API_KEY = "AIzaTestSecretKeyOne11111"; // Duplicate must dedupe
      delete process.env.GEMINI_MODEL;
      delete process.env.GEMINI_API_TIER;
      delete process.env.GEMINI_STRUCTURAL_MODEL;
      delete process.env.GEMINI_USE_VERTEX;
      process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";

      const rotationCalls = [];
      globalThis.fetch = async (url, init) => {
        const keyUsed = init?.headers?.["x-goog-api-key"] ?? init?.headers?.get?.("x-goog-api-key") ?? "";
        rotationCalls.push({ url: String(url), keyUsed });
        if (keyUsed === "AIzaTestSecretKeyOne11111") {
          return new Response(
            JSON.stringify({ error: { status: "RESOURCE_EXHAUSTED", message: "429 on key one" } }),
            { status: 429 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        bab1StartIndex: null,
                        paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const resMultiKeyLite = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.1" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Paragraf uji rotasi API key.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resMultiKeyLite.status, 200);
      assert.equal(rotationCalls.length, 2, `Expected immediate failover from Key #1 to Key #2 (2 calls), got ${JSON.stringify(rotationCalls)}`);
      assert.equal(rotationCalls[0].keyUsed, "AIzaTestSecretKeyOne11111");
      assert.equal(rotationCalls[1].keyUsed, "AIzaTestSecretKeyTwo22222");
      assert.ok(rotationCalls[1].url.includes("gemini-3.5-flash-lite"));
      const jsonMultiKeyLite = await resMultiKeyLite.json();
      assert.equal(jsonMultiKeyLite.activeKeyIndex, 1);
      assert.equal(jsonMultiKeyLite.fallbackOccurred, false);
      const rawMultiKeyLite = JSON.stringify(jsonMultiKeyLite);
      assert.equal(rawMultiKeyLite.includes("AIzaTestSecretKey"), false, "API keys must NEVER be exposed in response JSON");

      // Non-lite 3.7-flash hitting 429 on Key #1 rotates to Key #2 cleanly via GEMINI_STRUCTURAL_MODEL
      process.env.GEMINI_STRUCTURAL_MODEL = "gemini-3.7-flash";
      delete process.env.GEMINI_BATCH_MODEL;
      const nonLiteRotateCalls = [];
      globalThis.fetch = async (url, init) => {
        const keyUsed = init?.headers?.["x-goog-api-key"] ?? "";
        nonLiteRotateCalls.push({ url: String(url), keyUsed });
        if (String(url).includes("gemini-3.7-flash") && keyUsed === "AIzaTestSecretKeyOne11111") {
          return new Response(
            JSON.stringify({ error: { status: "RESOURCE_EXHAUSTED", message: "Quota hit for AIzaTestSecretKeyOne11111" } }),
            { status: 429 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        coverRange: null,
                        frontMatterRange: null,
                        tocRange: null,
                        bab1StartIndex: 0,
                        bibliographyHeadingIndex: null,
                        appendixHeadingIndex: null,
                        chapterIndices: [0],
                        detectedProperNouns: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const resNonLiteRotate = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.2" },
          body: JSON.stringify({
            mode: "pass1-map",
            paragraphs: [{ index: 0, text: "BAB I PENDAHULUAN", localRole: "heading1" }],
          }),
        })
      );
      assert.equal(resNonLiteRotate.status, 200);
      assert.equal(nonLiteRotateCalls.length, 2);
      assert.ok(nonLiteRotateCalls[0].url.includes("gemini-3.7-flash"));
      assert.equal(nonLiteRotateCalls[0].keyUsed, "AIzaTestSecretKeyOne11111");
      assert.ok(nonLiteRotateCalls[1].url.includes("gemini-3.7-flash"), "429 must rotate all configured keys on the current model before falling back");
      assert.equal(nonLiteRotateCalls[1].keyUsed, "AIzaTestSecretKeyTwo22222");
      const jsonNonLiteRotate = await resNonLiteRotate.json();
      assert.equal(jsonNonLiteRotate.modelUsed, "gemini-3.7-flash");
      assert.equal(jsonNonLiteRotate.activeKeyIndex, 1);

      // All keys failing 429 must never leak key material even if upstream error echoes key
      delete process.env.GEMINI_STRUCTURAL_MODEL;
      process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";
      globalThis.fetch = async (_url, init) => {
        const keyUsed = init?.headers?.["x-goog-api-key"] ?? "";
        return new Response(
          JSON.stringify({ error: { status: "RESOURCE_EXHAUSTED", message: `Limit exceeded for key ${keyUsed}` } }),
          { status: 429 }
        );
      };
      const resAllKeys429 = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.3" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Paragraf uji semua key habis.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resAllKeys429.status, 429);
      const rawAllKeys429 = JSON.stringify(await resAllKeys429.json());
      assert.equal(rawAllKeys429.includes("AIzaTestSecretKey"), false, "429 error response must never expose API key values");

      // Server route accepts mode: "pass1" & "pass2_batch" aliases cleanly
      globalThis.fetch = async () =>
        new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        coverRange: null,
                        frontMatterRange: null,
                        tocRange: null,
                        bab1StartIndex: 0,
                        bibliographyHeadingIndex: null,
                        appendixHeadingIndex: null,
                        chapterIndices: [0],
                        detectedProperNouns: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      const resPass1Alias = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.4" },
          body: JSON.stringify({
            mode: "pass1",
            outline: [{ index: 0, text: "BAB I PENDAHULUAN", localRole: "h1" }],
          }),
        })
      );
      assert.equal(resPass1Alias.status, 200);

      // Quoted / newline / comma-separated keys pasted into GEMINI_API_KEY + HTTP 401 failover -> valid Key #2
      delete process.env.GEMINI_API_KEYS;
      process.env.GEMINI_API_KEY = `" 'AIzaBadQuotedKey11111', \n "AIzaValidSecondKey22222"\n'AIzaBadQuotedKey11111' "`;
      delete process.env.GEMINI_MODEL;

      const authFailoverCalls = [];
      globalThis.fetch = async (url, init) => {
        const keyUsed = init?.headers?.["x-goog-api-key"] ?? init?.headers?.get?.("x-goog-api-key") ?? "";
        authFailoverCalls.push({ url: String(url), keyUsed });
        if (keyUsed === "AIzaBadQuotedKey11111") {
          return new Response(
            JSON.stringify({ error: { status: "UNAUTHENTICATED", message: "API key not valid." } }),
            { status: 401 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        bab1StartIndex: null,
                        paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const res401Failover = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.5" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Paragraf uji key dikutip dan 401 failover.", localRole: "body" }],
          }),
        })
      );
      assert.equal(res401Failover.status, 200);
      assert.equal(authFailoverCalls.length, 2, `Expected 401 on sanitized Key #1 then immediate 200 on Key #2; got ${JSON.stringify(authFailoverCalls)}`);
      assert.equal(authFailoverCalls[0].keyUsed, "AIzaBadQuotedKey11111", "Surrounding quotes must be stripped cleanly");
      assert.equal(authFailoverCalls[1].keyUsed, "AIzaValidSecondKey22222", "Second key in comma/newline GEMINI_API_KEY must be extracted cleanly");
      const json401Failover = await res401Failover.json();
      assert.equal(json401Failover.activeKeyIndex, 1);
      assert.equal(JSON.stringify(json401Failover).includes("AIza"), false, "No API key substring may leak in response");

      // AQ. Vertex AI Express key routing when GEMINI_USE_VERTEX="true" (aiplatform v1 -> v1beta1 404 fallback, role: 'user', systemInstruction parts)
      // vs AIza legacy key routing (generativelanguage v1beta + x-goog-api-key) + multi-key comma AQ. failover
      process.env.GEMINI_USE_VERTEX = "true";
      delete process.env.GEMINI_API_KEYS;
      process.env.GEMINI_API_KEY = '"AQ.AbTestVertexKey11111"';
      delete process.env.GEMINI_MODEL;

      const vertexRouteCalls = [];
      globalThis.fetch = async (url, init) => {
        const u = String(url);
        const body = JSON.parse(String(init?.body ?? "{}"));
        vertexRouteCalls.push({ url: u, headers: init?.headers, body });
        if (u.includes("/v1/publishers/google/models/")) {
          // Simulate preview model returning 404 on v1 -> must automatically fall back to v1beta1!
          return new Response(
            JSON.stringify({ error: { status: "NOT_FOUND", message: "Model preview only in v1beta1" } }),
            { status: 404 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        bab1StartIndex: null,
                        paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const resVertexAq = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.6" },
          body: JSON.stringify({
            mode: "pass2_batch",
            paragraphs: [{ index: 0, text: "Uji AQ Vertex AI key.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resVertexAq.status, 200);
      assert.equal(vertexRouteCalls.length, 2, `Expected v1 404 fallback to v1beta1; got ${JSON.stringify(vertexRouteCalls)}`);
      assert.equal(
        vertexRouteCalls[0].url,
        "https://aiplatform.googleapis.com/v1/publishers/google/models/gemini-3.5-flash-lite:generateContent?key=AQ.AbTestVertexKey11111"
      );
      assert.equal(
        vertexRouteCalls[1].url,
        "https://aiplatform.googleapis.com/v1beta1/publishers/google/models/gemini-3.5-flash-lite:generateContent?key=AQ.AbTestVertexKey11111"
      );
      assert.equal(vertexRouteCalls[0].headers?.["x-goog-api-key"], undefined, "AQ. key must authenticate via ?key= query param, not x-goog-api-key");
      assert.equal(vertexRouteCalls[0].body.contents?.[0]?.role, "user", "Vertex payload must explicitly include role: 'user'");
      assert.ok(Array.isArray(vertexRouteCalls[0].body.systemInstruction?.parts), "Vertex payload must use systemInstruction.parts");

      // Legacy AIza key still routes to generativelanguage v1beta with x-goog-api-key
      process.env.GEMINI_API_KEY = "AIzaSyLegacyRouteCheck99";
      const legacyUrls = [];
      globalThis.fetch = async (url, init) => {
        legacyUrls.push({ url: String(url), xGoogKey: init?.headers?.["x-goog-api-key"] });
        return new Response(
          JSON.stringify({
            candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: null, paragraphDecisions: [], editorialWarnings: [] }) }] } }],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };
      const resLegacyRoute = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.7" },
          body: JSON.stringify({ mode: "pass2-audit", paragraphs: [{ index: 0, text: "Uji AIza.", localRole: "body" }] }),
        })
      );
      assert.equal(resLegacyRoute.status, 200);
      assert.equal(legacyUrls[0].url, "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent");
      assert.equal(legacyUrls[0].xGoogKey, "AIzaSyLegacyRouteCheck99");

      // Multi-key quoted comma-separated AQ. failover: Key #1 (429/401) -> Key #2 (200), never leaking AQ. tokens
      delete process.env.GEMINI_API_KEY;
      process.env.GEMINI_API_KEYS = `"AQ.FirstLimitKey11111", 'AQ.SecondValidKey22222'`;
      const multiAqCalls = [];
      globalThis.fetch = async (url) => {
        const u = String(url);
        multiAqCalls.push(u);
        if (u.includes("AQ.FirstLimitKey11111")) {
          return new Response(
            JSON.stringify({ error: { status: "RESOURCE_EXHAUSTED", message: "Quota hit for AQ.FirstLimitKey11111" } }),
            { status: 429 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: null, paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }], editorialWarnings: [] }) }] } }],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };
      const resMultiAq = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.8" },
          body: JSON.stringify({ mode: "pass2-audit", paragraphs: [{ index: 0, text: "Uji rotasi AQ.", localRole: "body" }] }),
        })
      );
      assert.equal(resMultiAq.status, 200);
      assert.equal(multiAqCalls.length, 2);
      assert.ok(multiAqCalls[0].startsWith("https://aiplatform.googleapis.com/v1/publishers/google/models/gemini-3.5-flash-lite:generateContent?key=AQ.FirstLimitKey11111"));
      assert.ok(multiAqCalls[1].startsWith("https://aiplatform.googleapis.com/v1/publishers/google/models/gemini-3.5-flash-lite:generateContent?key=AQ.SecondValidKey22222"));
      const jsonMultiAq = await resMultiAq.json();
      assert.equal(jsonMultiAq.activeKeyIndex, 1);
      assert.equal(jsonMultiAq.fallbackOccurred, false);
      assert.equal(JSON.stringify(jsonMultiAq).includes("AQ."), false, "AQ. keys must NEVER be leaked in response JSON");

      // HTTP 403 rotation (default GEMINI_USE_VERTEX unset -> direct Google AI Studio without Vertex):
      // Key #1 returning 403 must immediately rotate to Key #2 returning 200 on current model,
      // and only fall back to secondary models once ALL configured keys have been attempted.
      delete process.env.GEMINI_USE_VERTEX;
      process.env.GEMINI_API_KEYS = `"AQ.ForbiddenKey11111", "AQ.AllowedKey22222"`;
      delete process.env.GEMINI_API_KEY;
      delete process.env.GEMINI_MODEL;

      const calls403 = [];
      globalThis.fetch = async (url, init) => {
        const u = String(url);
        const xKey = init?.headers?.["x-goog-api-key"] ?? "";
        calls403.push({ url: u, xKey });
        if (xKey === "AQ.ForbiddenKey11111" || u.includes("AQ.ForbiddenKey11111")) {
          return new Response(
            JSON.stringify({ error: { status: "PERMISSION_DENIED", message: "API key does not have permission" } }),
            { status: 403 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        bab1StartIndex: null,
                        paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const res403Rotate = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.9" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji rotasi 403 key pertama ke key kedua.", localRole: "body" }],
          }),
        })
      );
      assert.equal(res403Rotate.status, 200);
      assert.equal(calls403.length, 2, `Expected immediate 403 key failover in 2 calls; got ${JSON.stringify(calls403)}`);
      assert.ok(calls403[0].url.startsWith("https://generativelanguage.googleapis.com/") && calls403[0].url.includes("gemini-3.5-flash-lite") && calls403[0].xKey === "AQ.ForbiddenKey11111");
      assert.ok(calls403[1].url.startsWith("https://generativelanguage.googleapis.com/") && calls403[1].url.includes("gemini-3.5-flash-lite") && calls403[1].xKey === "AQ.AllowedKey22222");
      const json403Rotate = await res403Rotate.json();
      assert.equal(json403Rotate.activeKeyIndex, 1);
      assert.equal(json403Rotate.fallbackOccurred, false);

      // Non-lite 3.7-flash: Key #1=403 & Key #2=403 -> tries ALL keys on 3.7-flash BEFORE falling back to 3.5-flash-lite
      process.env.GEMINI_STRUCTURAL_MODEL = "gemini-3.7-flash";
      delete process.env.GEMINI_BATCH_MODEL;
      const allKeys403NonLiteCalls = [];
      globalThis.fetch = async (url) => {
        const u = String(url);
        allKeys403NonLiteCalls.push(u);
        if (u.includes("gemini-3.7-flash")) {
          return new Response(
            JSON.stringify({ error: { status: "PERMISSION_DENIED", message: "No 3.7 access" } }),
            { status: 403 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", coverRange: null, frontMatterRange: null, tocRange: null, bab1StartIndex: 0, bibliographyHeadingIndex: null, appendixHeadingIndex: null, chapterIndices: [0], detectedProperNouns: [] }) }] } }],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };
      const resAllKeys403Fallback = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.10" },
          body: JSON.stringify({
            mode: "pass1-map",
            paragraphs: [{ index: 0, text: "BAB I PENDAHULUAN", localRole: "h1" }],
          }),
        })
      );
      assert.equal(resAllKeys403Fallback.status, 200);
      assert.equal(
        allKeys403NonLiteCalls.filter((u) => u.includes("gemini-3.7-flash")).length,
        2,
        `All 2 keys must be tried on 3.7-flash before falling back; got ${JSON.stringify(allKeys403NonLiteCalls)}`
      );
      assert.ok(allKeys403NonLiteCalls[2].includes("gemini-3.5-flash-lite"));

      // All keys returning 403 across all models (Vertex array body + legacy object body echoing key):
      // returns concise sanitized fallback reason to UI (no overly long banner) while logging full project/reason/message via console.error without secrets
      process.env.GEMINI_API_KEYS = "AQ.DeadKeyOne11111, AIzaDeadKeyTwo22222";
      delete process.env.GEMINI_API_KEY;
      delete process.env.GEMINI_STRUCTURAL_MODEL;
      delete process.env.GEMINI_BATCH_MODEL;

      const capturedErrorLogs = [];
      const prevConsoleError = console.error;
      console.error = (...args) => capturedErrorLogs.push(args.map((a) => String(a)).join(" "));
      try {
        globalThis.fetch = async (url, init) => {
          const u = String(url);
          const xKey = init?.headers?.["x-goog-api-key"] ?? "";
          if (u.includes("AQ.DeadKeyOne11111") || xKey === "AQ.DeadKeyOne11111") {
            return new Response(
              JSON.stringify([
                {
                  error: {
                    code: 403,
                    status: "PERMISSION_DENIED",
                    message: "Vertex Express project 99887766 lacks billing for AQ.DeadKeyOne11111 on aiplatform.googleapis.com",
                    details: [{ reason: "BILLING_DISABLED", metadata: { consumer: "projects/99887766", service: "aiplatform.googleapis.com" } }],
                  },
                },
              ]),
              { status: 403 }
            );
          }
          const badKey = init?.headers?.["x-goog-api-key"] ?? "unknown";
          return new Response(
            JSON.stringify({
              error: {
                status: "PERMISSION_DENIED",
                message: `Generative Language API disabled for project 11223344 key ${badKey}`,
                details: [{ reason: "SERVICE_DISABLED", metadata: { consumer: "projects/11223344", service: "generativelanguage.googleapis.com" } }],
              },
            }),
            { status: 403 }
          );
        };

        const resAll403Diag = await aiAnalyzePost(
          new Request("http://localhost/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.11" },
            body: JSON.stringify({
              mode: "pass2-audit",
              paragraphs: [{ index: 0, text: "Uji diagnostik 403 semua key.", localRole: "body" }],
            }),
          })
        );
        assert.equal(resAll403Diag.status, 403);
        const body403Diag = await resAll403Diag.json();
        const serialized403Diag = JSON.stringify(body403Diag);
        assert.equal(
          serialized403Diag.includes("AQ.DeadKeyOne11111") || serialized403Diag.includes("AIzaDeadKeyTwo22222"),
          false,
          `403 response must NEVER expose raw API keys; got ${serialized403Diag}`
        );
        assert.ok(
          body403Diag.reason.includes("key#1") &&
            body403Diag.reason.includes("key#2") &&
            body403Diag.reason.includes("BILLING_DISABLED") &&
            body403Diag.reason.includes("SERVICE_DISABLED") &&
            body403Diag.reason.length <= 260,
          `Expected concise sanitized UI fallback summary (<=260 chars); got (${body403Diag.reason.length} chars): ${body403Diag.reason}`
        );
        assert.ok(
          capturedErrorLogs.some(
            (l) =>
              l.includes("BILLING_DISABLED") &&
              l.includes("projects/99887766") &&
              !l.includes("AQ.DeadKeyOne11111")
          ),
          `Server console.error must log full project/reason details without exposing API key; logs=${JSON.stringify(capturedErrorLogs)}`
        );
        assert.ok(
          capturedErrorLogs.some(
            (l) =>
              l.includes("SERVICE_DISABLED") &&
              l.includes("projects/11223344") &&
              !l.includes("AIzaDeadKeyTwo22222")
          ),
          `Server console.error must log full key#2 project/reason details without exposing API key; logs=${JSON.stringify(capturedErrorLogs)}`
        );
      } finally {
        console.error = prevConsoleError;
      }

      // Process-lifetime Vertex circuit breaker when GEMINI_USE_VERTEX="true":
      // First Vertex 403 SERVICE_DISABLED immediately switches AQ key to AI Studio AND permanently disables
      // Vertex for the process lifetime so subsequent keys/models never touch aiplatform.googleapis.com again.
      process.env.GEMINI_USE_VERTEX = "true";
      process.env.GEMINI_API_KEY = "AQ.AiStudioFallbackKey11";
      delete process.env.GEMINI_API_KEYS;
      process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";

      const aqSwitchCalls = [];
      globalThis.fetch = async (url, init) => {
        const u = String(url);
        aqSwitchCalls.push({ url: u, xGoogKey: init?.headers?.["x-goog-api-key"] });
        if (u.startsWith("https://aiplatform.googleapis.com/")) {
          return new Response(
            JSON.stringify({
              error: {
                code: 403,
                status: "PERMISSION_DENIED",
                message: "Agent Platform API has not been used in project 770184884688 before or it is disabled.",
                details: [
                  {
                    reason: "SERVICE_DISABLED",
                    metadata: { consumer: "projects/770184884688", service: "aiplatform.googleapis.com" },
                  },
                ],
              },
            }),
            { status: 403 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        bab1StartIndex: null,
                        paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const resAqFirst = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.12" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji key AQ AI Studio lokal.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resAqFirst.status, 200);
      assert.equal(
        aqSwitchCalls.length,
        2,
        `Expected Vertex 403 SERVICE_DISABLED -> AI Studio 200 in 2 calls; got ${JSON.stringify(aqSwitchCalls)}`
      );
      assert.ok(aqSwitchCalls[0].url.startsWith("https://aiplatform.googleapis.com/v1/"));
      assert.equal(
        aqSwitchCalls[1].url,
        "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent"
      );
      assert.equal(aqSwitchCalls[1].xGoogKey, "AQ.AiStudioFallbackKey11");
      const jsonAqFirst = await resAqFirst.json();
      assert.equal(jsonAqFirst.modelUsed, "gemini-3.5-flash-lite");
      assert.equal(jsonAqFirst.fallbackOccurred, false);
      assert.equal(
        JSON.stringify(jsonAqFirst).includes("AQ.AiStudioFallbackKey11"),
        false,
        "Response must never expose AQ. key"
      );

      // Subsequent request with a DIFFERENT key & DIFFERENT model even while GEMINI_USE_VERTEX="true"
      // must STILL skip Vertex permanently in 1 hop due to process-lifetime circuit breaker.
      process.env.GEMINI_API_KEY = "AQ.FreshPoolKeyAfterBreaker99";
      delete process.env.GEMINI_BATCH_MODEL;
      const resAqCached = await aiAnalyzePost(
        new Request("http://localhost/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.13" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji circuit breaker Vertex permanen batch berikutnya.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resAqCached.status, 200);
      assert.equal(
        aqSwitchCalls.length,
        3,
        `Expected Vertex circuit breaker to skip Vertex permanently in 1 hop (total 3); got ${aqSwitchCalls.length}`
      );
      assert.equal(
        aqSwitchCalls[2].url,
        "https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent"
      );
      assert.equal(aqSwitchCalls[2].xGoogKey, "AQ.FreshPoolKeyAfterBreaker99");
    } finally {
      modelCooldownUntil.clear();
      globalThis.fetch = prevFetchKeys;
      if (prevUseVertexEnv === undefined) delete process.env.GEMINI_USE_VERTEX;
      else process.env.GEMINI_USE_VERTEX = prevUseVertexEnv;
      if (prevKeyEnv === undefined) delete process.env.GEMINI_API_KEY;
      else process.env.GEMINI_API_KEY = prevKeyEnv;
      if (prevKeysEnv === undefined) delete process.env.GEMINI_API_KEYS;
      else process.env.GEMINI_API_KEYS = prevKeysEnv;
      if (prevModelEnv === undefined) delete process.env.GEMINI_MODEL;
      else process.env.GEMINI_MODEL = prevModelEnv;
      if (prevTierEnv === undefined) delete process.env.GEMINI_API_TIER;
      else process.env.GEMINI_API_TIER = prevTierEnv;
      if (prevStructuralEnv === undefined) delete process.env.GEMINI_STRUCTURAL_MODEL;
      else process.env.GEMINI_STRUCTURAL_MODEL = prevStructuralEnv;
      if (prevBatchEnv === undefined) delete process.env.GEMINI_BATCH_MODEL;
      else process.env.GEMINI_BATCH_MODEL = prevBatchEnv;
    }

    // Case F: Mixed Document Pre-Filtering (500 monospace/SQL + TOC/fldSimple/oMath + 300 prose)
    // Excludes ALL code/SQL/TOC/math paragraphs from Pass 2 payloads, preserves original monospace font + indent + single spacing
    {
      const mixedZip = new JSZip();
      mixedZip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
      );
      mixedZip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
      );
      mixedZip.file(
        "word/styles.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
      );
      const mixedParts = [
        `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>ANALISIS BASIS DATA</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>`,
        `<w:p><w:fldSimple w:instr="TOC \\o &quot;1-3&quot;"><w:r><w:t>BAB I PENDAHULUAN.....1</w:t></w:r></w:fldSimple></w:p>`,
        `<w:p><w:r><w:t xml:space="preserve">BAB II METODE..........12</w:t></w:r></w:p>`,
        `<w:p><m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath></m:oMathPara><w:r><w:t> (Persamaan 1.1)</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`,
      ];
      for (let i = 0; i < 300; i++) {
        mixedParts.push(
          `<w:p><w:r><w:t>Paragraf prosa ke-${i + 1} menganalisis tools dan framework basis data di perusahaan.</w:t></w:r></w:p>`
        );
      }
      mixedParts.push(`<w:p><w:r><w:t>LAMPIRAN A</w:t></w:r></w:p>`);
      for (let i = 0; i < 500; i++) {
        if (i % 4 === 0) {
          mixedParts.push(
            `<w:p><w:pPr><w:ind w:left="720"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr><w:t>-- === SQL Query Block ${i + 1} ===</w:t></w:r></w:p>`
          );
        } else if (i % 4 === 1) {
          mixedParts.push(
            `<w:p><w:r><w:t>SELECT framework_id, tools_name FROM systems_log_${i + 1} WHERE status = 'ok';</w:t></w:r></w:p>`
          );
        } else if (i % 4 === 2) {
          mixedParts.push(
            `<w:p><w:pPr><w:pStyle w:val="Code"/></w:pPr><w:r><w:t>CREATE TABLE tbl_audit_${i + 1} (id INT NOT NULL PRIMARY KEY);</w:t></w:r></w:p>`
          );
        } else {
          mixedParts.push(
            `<w:p><w:r><w:t>INSERT INTO tbl_audit_${i + 1} VALUES (${i + 1}, 'tools'); END;</w:t></w:r></w:p>`
          );
        }
      }
      mixedZip.file(
        "word/document.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${mixedParts.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`
      );
      const mixedFile = new File([await mixedZip.generateAsync({ type: "nodebuffer" })], "mixed-code-prose.docx", { type: DOCX_MIME });
      const mixedBlocks = await classifyDocxBlocksForAnalysis(mixedFile, idSkripsiRule);

      const prevFetchMixed = globalThis.fetch;
      let pass2UploadedCount = 0;
      const uploadedPass2Texts = [];
      let mixedBatchCount = 0;
      try {
        globalThis.fetch = async (_url, init) => {
          const body = JSON.parse(String(init?.body ?? "{}"));
          if (body.mode === "pass1-map") {
            return new Response(
              JSON.stringify({
                documentMap: {
                  documentLanguage: "id",
                  coverRange: [0, 1],
                  frontMatterRange: [2, 5],
                  tocRange: [2, 4],
                  bab1StartIndex: 6,
                  bibliographyHeadingIndex: null,
                  appendixHeadingIndex: 307,
                  chapterIndices: [2, 6, 307],
                  detectedProperNouns: [],
                },
                requestedModel: "gemini-3.5-flash-lite",
                modelUsed: "gemini-3.5-flash-lite",
                winningModel: "gemini-3.5-flash-lite",
                fallbackOccurred: false,
                source: "ai",
              }),
              { status: 200, headers: { "Content-Type": "application/json" } }
            );
          }
          mixedBatchCount++;
          pass2UploadedCount += body.paragraphs.length;
          for (const p of body.paragraphs) uploadedPass2Texts.push(p.text);
          return new Response(
            JSON.stringify({
              documentLanguage: "id",
              detectedProperNouns: [],
              bab1StartIndex: 6,
              paragraphDecisions: [],
              editorialWarnings: [],
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };

        const mixedAiRes = await analyzeDocumentWithAi(mixedFile, mixedBlocks, undefined, idSkripsiRule);
        assert.ok(mixedBatchCount <= 10, `500 code/SQL + 300 prose must pack into <=10 Pass 2 batches at 38/batch (got ${mixedBatchCount})`);
        assert.ok(pass2UploadedCount <= 310, `All 500 code/SQL + TOC/math lines must be excluded from Pass 2 (uploaded ${pass2UploadedCount})`);
        assert.equal(
          uploadedPass2Texts.some((t) => /SQL Query Block|SELECT framework_id|CREATE TABLE|INSERT INTO|Persamaan 1\.1|BAB II METODE\.{5}/i.test(t)),
          false,
          "No monospace, SQL/code, TOC dot-leader, fldSimple, or oMath paragraphs may be uploaded to Pass 2"
        );

        // Even if forced patches/italics target code paragraph index, docxEngine must preserve Courier New, left indent, single spacing, and apply ZERO italics/patches
        const hostileMixedAi = {
          ...mixedAiRes,
          paragraphDecisions: [
            {
              index: 308,
              role: "body",
              italicTerms: ["SQL", "Query", "Block"],
              textPatches: [{ find: "Query", replace: "Kueri", reason: "test" }],
            },
            {
              index: 309,
              role: "body",
              italicTerms: ["framework_id", "tools_name", "SELECT"],
              textPatches: [{ find: "tools_name", replace: "nama_alat" }],
            },
          ],
        };
        const fixedMixedBlob = await autoFixDocx(mixedFile, idSkripsiRule, {
          mode: "ai",
          aiAnalysis: hostileMixedAi,
        });
        const fixedMixedDoc = parser.parseFromString(
          await (await JSZip.loadAsync(await fixedMixedBlob.arrayBuffer())).file("word/document.xml").async("text"),
          "application/xml"
        );
        const mixedOutPs = Array.from(fixedMixedDoc.getElementsByTagNameNS(W_NS, "p"));
        const courierCodeP = mixedOutPs.find((p) => getParaText(p).includes("SQL Query Block 1"));
        assert.ok(courierCodeP, "Courier New SQL paragraph missing after autoFixDocx");
        assert.equal(getParaText(courierCodeP).includes("Query"), true, "textPatches must NEVER alter code paragraph");
        const courierRuns = directChildren(courierCodeP, "r");
        assert.equal(
          attrW(directChild(directChild(courierRuns[0], "rPr"), "rFonts"), "ascii"),
          "Courier New",
          "Original monospace font (Courier New) must be preserved on code blocks"
        );
        for (const r of courierRuns) {
          const iEl = directChild(directChild(r, "rPr"), "i");
          assert.ok(!iEl || attrW(iEl, "val") === "0", "Code runs must NEVER be italicized");
        }
        const courierPPr = directChild(courierCodeP, "pPr");
        assert.equal(attrW(directChild(courierPPr, "spacing"), "line"), "240", "Code paragraph must maintain single spacing (line=240)");
        assert.ok(Number(attrW(directChild(courierPPr, "ind"), "left") ?? 0) >= 720, "Code paragraph left indentation must be preserved");
        assert.equal(attrW(directChild(courierPPr, "ind"), "firstLine"), "0", "Code paragraph must not receive prose firstLine indent");

        const unshadedSqlP = mixedOutPs.find((p) => getParaText(p).includes("SELECT framework_id"));
        assert.ok(unshadedSqlP);
        assert.equal(getParaText(unshadedSqlP).includes("tools_name"), true, "SQL line must remain unpatched");
        for (const r of directChildren(unshadedSqlP, "r")) {
          const iEl = directChild(directChild(r, "rPr"), "i");
          assert.ok(!iEl || attrW(iEl, "val") === "0", "SQL line must NEVER receive EYD italics");
        }

        // Case G: HTTP 429 Cooldown Retry & Resume (waits cooldown with live progress, clears exhaustedModels, completes 3/3 batches cleanly)
        const cooldownZip = new JSZip();
        cooldownZip.file("[Content_Types].xml", await mixedZip.file("[Content_Types].xml").async("text"));
        cooldownZip.file("_rels/.rels", await mixedZip.file("_rels/.rels").async("text"));
        cooldownZip.file("word/styles.xml", await mixedZip.file("word/styles.xml").async("text"));
        const cdParts = [
          `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>`,
          `<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`,
        ];
        for (let i = 0; i < 80; i++) {
          cdParts.push(`<w:p><w:r><w:t>Paragraf uji cooldown ke-${i + 1} pada dokumen akademik.</w:t></w:r></w:p>`);
        }
        cooldownZip.file(
          "word/document.xml",
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${cdParts.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`
        );
        const cdFile = new File([await cooldownZip.generateAsync({ type: "nodebuffer" })], "cooldown-test.docx", { type: DOCX_MIME });
        const cdBlocks = await classifyDocxBlocksForAnalysis(cdFile, idSkripsiRule);

        let cdBatchCalls = 0;
        let hitBatch2Cooldown = false;
        let exhaustedModelsClearedOnResume = false;
        const cdProgressEvents = [];
        globalThis.fetch = async (_url, init) => {
          const body = JSON.parse(String(init?.body ?? "{}"));
          if (body.mode === "pass1-map") {
            return new Response(
              JSON.stringify({
                documentMap: {
                  documentLanguage: "id",
                  coverRange: [0, 0],
                  frontMatterRange: null,
                  tocRange: null,
                  bab1StartIndex: 1,
                  bibliographyHeadingIndex: null,
                  appendixHeadingIndex: null,
                  chapterIndices: [1],
                  detectedProperNouns: [],
                },
                requestedModel: "gemini-3.5-flash-lite",
                modelUsed: "gemini-3.5-flash-lite",
                winningModel: "gemini-3.5-flash-lite",
                fallbackOccurred: false,
                source: "ai",
              }),
              { status: 200, headers: { "Content-Type": "application/json" } }
            );
          }
          cdBatchCalls++;
          if (cdBatchCalls === 2 && !hitBatch2Cooldown) {
            hitBatch2Cooldown = true;
            return new Response(
              JSON.stringify({
                error: "AI_UPSTREAM_ERROR",
                status: 429,
                reason: "gemini-3.5-flash-lite: 429 (kuota)",
                exhaustedModels: ["gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-3.7-flash"],
              }),
              { status: 429, headers: { "Content-Type": "application/json" } }
            );
          }
          if (hitBatch2Cooldown && cdBatchCalls === 3) {
            exhaustedModelsClearedOnResume = !body.exhaustedModels || body.exhaustedModels.length === 0;
          }
          return new Response(
            JSON.stringify({
              documentLanguage: "id",
              detectedProperNouns: [],
              bab1StartIndex: 1,
              paragraphDecisions: [],
              editorialWarnings: [],
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };

        const cdStart = Date.now();
        const resCooldownResume = await analyzeDocumentWithAi(
          cdFile,
          cdBlocks,
          (ev) => cdProgressEvents.push(ev),
          idSkripsiRule
        );
        const cdElapsed = Date.now() - cdStart;
        assert.ok(cdElapsed >= 14_800, `Production default 429 cooldown must wait ~15000ms; waited ${cdElapsed}ms`);
        assert.equal(exhaustedModelsClearedOnResume, true, "exhaustedModels must be cleared after 15s cooldown before retrying resumed batch");
        assert.equal(resCooldownResume.source, "ai");
        assert.equal(resCooldownResume.batchesCompleted, 3, `Expected 3/3 batches completed after cooldown resume, got ${resCooldownResume.batchesCompleted}`);
        assert.equal(resCooldownResume.batchesTotal, 3);
        assert.ok(
          cdProgressEvents.some((e) => e.phase === "cooldown" && /Menunggu jeda kuota AI \(15 dtk\) untuk melanjutkan batch 2\/3/.test(e.message ?? "")),
          `Expected live cooldown progress notice 'Menunggu jeda kuota AI (15 dtk) untuk melanjutkan batch 2/3'; got ${JSON.stringify(cdProgressEvents)}`
        );
      } finally {
        globalThis.fetch = prevFetchMixed;
      }
    }

    // Case H: Stress-Test Regression Guards (80-page IS report bugs):
    // 1. Multi-paragraph <w:tc> table cells NEVER merge (<w:p> attributes & currency lines preserved)
    // 2. UML/ERD cardinality (0..N, 1..N, 0..1, 1..*), ellipsis (...), ../ paths & snake/camelCase protected in cleanup & textPatches
    // 3. Single blank separator paragraph between Consolas code/SQL blocks preserved (2+ collapsed to 1)
    // 4. Hybrid KBBI+acronym ('format CDR', 'sistem CNC', 'file PDF') never italicizes KBBI portion & captions stay clean
    {
      const stressZip = new JSZip();
      stressZip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
      );
      stressZip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
      );
      stressZip.file(
        "word/styles.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
      );
      stressZip.file(
        "word/document.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
          `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Entitas</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Atribut</w:t></w:r></w:p></w:tc></w:tr>` +
          `<w:tr><w:tc><w:p><w:r><w:t>Pengguna</w:t></w:r></w:p></w:tc>` +
          `<w:tc>` +
            `<w:p><w:r><w:t>id_pengguna (PK)</w:t></w:r></w:p>` +
            `<w:p><w:r><w:t>nama_pengguna</w:t></w:r></w:p>` +
            `<w:p><w:r><w:t>username</w:t></w:r></w:p>` +
            `<w:p><w:r><w:t>kata_sandi</w:t></w:r></w:p>` +
            `<w:p><w:r><w:t>peran_akses</w:t></w:r></w:p>` +
            `<w:p><w:r><w:t>(Rp9 juta – Rp12,6 juta / tahun)</w:t></w:r></w:p>` +
          `</w:tc></w:tr></w:tbl>` +
          `<w:p><w:r><w:t>Notasi 1 : 0..N dan 1 : 1..N serta 0..1 dan 1..* untuk relasi... lihat ../config/schema atau idPengguna serta stray.. titik.</w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr><w:t>CREATE TABLE pengguna (id INT PRIMARY KEY);</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>   </w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr><w:t>CREATE TABLE transaksi (id INT PRIMARY KEY);</w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr><w:t>CREATE TABLE log_a (id INT);</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t></w:t></w:r></w:p>` +
          `<w:p><w:r><w:t></w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr><w:t>CREATE TABLE log_b (id INT);</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>Desain disimpan dalam format CDR, diproses sistem CNC, serta diekspor ke file PDF dan modul machine learning.</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>Gambar 3.1 Struktur desain format CDR dengan sistem CNC</w:t></w:r></w:p>` +
          `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>` +
          `</w:body></w:document>`
      );
      const stressFile = new File([await stressZip.generateAsync({ type: "nodebuffer" })], "stress-fixes.docx", { type: DOCX_MIME });

      // Check patch sanitizer directly rejects 0..N->0.N, 1..N->1.N, ..., ../, snake_case, camelCase
      assert.equal(isSafeTextPatch("0..N", "0.N", "Notasi 1 : 0..N dan 1 : 1..N"), false);
      assert.equal(isSafeTextPatch("1..N", "1.N", "Notasi 1 : 0..N dan 1 : 1..N"), false);
      assert.equal(isSafeTextPatch("..", ".", "Notasi 1 : 0..N dan 1 : 1..N"), false);
      assert.equal(isSafeTextPatch("id_pengguna", "id pengguna", "Kolom id_pengguna"), false);
      assert.equal(isSafeTextPatch("idPengguna", "id pengguna", "Atribut idPengguna"), false);
      assert.equal(isSafeTextPatch("../config", "./config", "Jalur ../config/schema"), false);

      // Run with AI mode trying bad textPatches & hybrid KBBI+acronym italicTerms
      // Direct <w:p> indices under <w:body>: 0=BAB I, (<w:tbl> not a <w:p>), 1=Notasi 1, 2..8=code/empty, 9=Desain format CDR..., 10=Gambar 3.1
      const sanitizedStress = sanitizeRawAiResponse(
        {
          documentLanguage: "id",
          detectedProperNouns: [],
          bab1StartIndex: 0,
          paragraphDecisions: [
            {
              index: 1,
              role: "body",
              textPatches: [
                { find: "0..N", replace: "0.N" },
                { find: "1..N", replace: "1.N" },
                { find: "..", replace: "." },
              ],
              italicTerms: [],
            },
            {
              index: 9,
              role: "body",
              italicTerms: ["format CDR", "sistem CNC", "file PDF", "modul machine learning"],
            },
          ],
          editorialWarnings: [],
        },
        new Set([0, 1, 9, 10]),
        new Map([
          [1, "Notasi 1 : 0..N dan 1 : 1..N serta 0..1 dan 1..* untuk relasi... lihat ../config/schema atau idPengguna serta stray.. titik."],
          [9, "Desain disimpan dalam format CDR, diproses sistem CNC, serta diekspor ke file PDF dan modul machine learning."],
          [10, "Gambar 3.1 Struktur desain format CDR dengan sistem CNC"],
        ])
      );
      assert.equal(
        sanitizedStress.paragraphDecisions[0].textPatches?.length ?? 0,
        0,
        `Bad 0..N/1..N/.. patches must all be rejected; got ${JSON.stringify(sanitizedStress.paragraphDecisions[0].textPatches)}`
      );

      for (const mode of ["standard", "ai"]) {
        const outStressBlob = await autoFixDocx(stressFile, idSkripsiRule, {
          mode,
          ...(mode === "ai"
            ? {
                aiAnalysis: {
                  ...sanitizedStress,
                  roleSuggestions: [],
                  source: "ai",
                },
              }
            : {}),
        });
        const outStressDoc = parser.parseFromString(
          await (await JSZip.loadAsync(await outStressBlob.arrayBuffer())).file("word/document.xml").async("text"),
          "application/xml"
        );

        // 1. Check multi-paragraph <w:tc> cell retains all 6 <w:p> attributes intact
        const outTbl = outStressDoc.getElementsByTagNameNS(W_NS, "tbl")[0];
        const row2Cells = directChildren(directChildren(outTbl, "tr")[1], "tc");
        const attrCellPs = directChildren(row2Cells[1], "p");
        assert.equal(
          attrCellPs.length,
          6,
          `${mode}: Multi-paragraph table cell must retain all 6 <w:p> lines, got ${attrCellPs.length}: ${JSON.stringify(attrCellPs.map((p) => getParaText(p)))}`
        );

        // 2. Check cardinality (0..N, 1..N, 0..1, 1..*), ellipsis (...), and ../ path stay verbatim while stray.. cleans in AI
        const outBodyPs = directChildren(outStressDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
        const cardPara = outBodyPs.find((p) => getParaText(p).includes("Notasi 1 :"));
        assert.ok(cardPara, "Cardinality test paragraph missing");
        const cardText = getParaText(cardPara);
        assert.ok(cardText.includes("0..N"), `${mode}: 0..N lost: ${cardText}`);
        assert.ok(cardText.includes("1..N"), `${mode}: 1..N lost: ${cardText}`);
        assert.ok(cardText.includes("0..1"), `${mode}: 0..1 lost: ${cardText}`);
        assert.ok(cardText.includes("1..*"), `${mode}: 1..* lost: ${cardText}`);
        assert.ok(cardText.includes("relasi..."), `${mode}: ellipsis lost: ${cardText}`);
        assert.ok(cardText.includes("../config/schema"), `${mode}: ../ path lost: ${cardText}`);
        if (mode === "ai") {
          assert.ok(cardText.includes("stray. titik."), `${mode}: genuine stray.. sentence typo should still clean cleanly: ${cardText}`);
        }

        // 3. Check single blank separator preserved between Consolas SQL blocks, and 2 blanks collapsed to 1
        const cTable1Idx = outBodyPs.findIndex((p) => getParaText(p).includes("CREATE TABLE pengguna"));
        const cTable2Idx = outBodyPs.findIndex((p) => getParaText(p).includes("CREATE TABLE transaksi"));
        assert.equal(cTable2Idx - cTable1Idx, 2, `${mode}: Single blank separator between code blocks must stay (diff=2, got ${cTable2Idx - cTable1Idx})`);
        if (mode === "ai") {
          const logAIdx = outBodyPs.findIndex((p) => getParaText(p).includes("CREATE TABLE log_a"));
          const logBIdx = outBodyPs.findIndex((p) => getParaText(p).includes("CREATE TABLE log_b"));
          assert.equal(logBIdx - logAIdx, 2, `${mode}: 2 consecutive blanks between code blocks must collapse down to 1 separator (diff=2, got ${logBIdx - logAIdx})`);
        }

        // 4. Check KBBI + acronym ('format CDR', 'sistem CNC', 'file PDF') never italicizes 'format', while 'machine learning' works cleanly & caption stays clean
        if (mode === "ai") {
          const eydPara = outBodyPs.find((p) => getParaText(p).includes("format CDR") && !getParaText(p).startsWith("Gambar 3.1"));
          assert.ok(eydPara);
          const italicTexts = directChildren(eydPara, "r")
            .filter((r) => {
              const iEl = directChild(directChild(r, "rPr"), "i");
              return Boolean(iEl && attrW(iEl, "val") !== "0");
            })
            .map((r) => getParaText(r).trim())
            .filter(Boolean);
          assert.equal(
            italicTexts.some((t) => /\b(?:format|sistem|file|CDR|CNC|PDF)\b/i.test(t)),
            false,
            `Hybrid KBBI+acronym must NEVER italicize 'format', 'sistem', 'file', or acronyms; got italicized runs=${JSON.stringify(italicTexts)}`
          );
          assert.ok(
            italicTexts.some((t) => /machine learning/i.test(t)),
            `Stripping leading KBBI 'modul' from 'modul machine learning' must still italicize 'machine learning'; got ${JSON.stringify(italicTexts)}`
          );

          const capPara = outBodyPs.find((p) => getParaText(p).startsWith("Gambar 3.1"));
          assert.ok(capPara);
          const capItalics = directChildren(capPara, "r").filter((r) => {
            const iEl = directChild(directChild(r, "rPr"), "i");
            return Boolean(iEl && attrW(iEl, "val") !== "0");
          });
          assert.equal(capItalics.length, 0, "Caption without explicit AI foreign term must have 0 EYD italics");
        }
      }
    }

    // Case I: Transient 503 Overload Cooldown & End-of-Pass Recovery Sweep (3/6 initial -> 6/6 recovered cleanly)
    {
      const overloadZip = new JSZip();
      overloadZip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
      );
      overloadZip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
      );
      overloadZip.file(
        "word/styles.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
      );
      const ovParts = [
        `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`,
      ];
      for (let i = 0; i < 200; i++) {
        ovParts.push(
          `<w:p><w:r><w:t>Paragraf uji pemulihan server padat ke-${i + 1} pada aplikasi berbasis cloud.</w:t></w:r></w:p>`
        );
      }
      overloadZip.file(
        "word/document.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${ovParts.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`
      );
      const ovFile = new File([await overloadZip.generateAsync({ type: "nodebuffer" })], "overload-6batch.docx", { type: DOCX_MIME });
      const ovBlocks = await classifyDocxBlocksForAnalysis(ovFile, idSkripsiRule);

      const prevFetchOv = globalThis.fetch;
      const attemptCountByFirstIdx = new Map();
      const ovProgress = [];
      try {
        globalThis.fetch = async (_url, init) => {
          const payload = JSON.parse(String(init?.body ?? "{}"));
          if (payload.mode === "pass1-map") {
            return new Response(
              JSON.stringify({
                documentMap: {
                  documentLanguage: "id",
                  coverRange: [0, 0],
                  frontMatterRange: null,
                  tocRange: null,
                  bab1StartIndex: 1,
                  bibliographyHeadingIndex: null,
                  appendixHeadingIndex: null,
                  chapterIndices: [1],
                  detectedProperNouns: [],
                },
                requestedModel: "gemini-3.5-flash-lite",
                modelUsed: "gemini-3.5-flash-lite",
                winningModel: "gemini-3.5-flash-lite",
                fallbackOccurred: false,
                source: "ai",
              }),
              { status: 200, headers: { "Content-Type": "application/json" } }
            );
          }

          const firstIdx = payload.paragraphs?.[0]?.index ?? 0;
          const count = (attemptCountByFirstIdx.get(firstIdx) ?? 0) + 1;
          attemptCountByFirstIdx.set(firstIdx, count);

          // Simulate batches 4..6 (firstIdx >= 114 for 38/batch) failing initial pass + client retries + inline cooldowns (first 4 attempts each),
          // then recovering cleanly on the end-of-Pass-2 sweep (attempt >= 5 / later retry)!
          if (firstIdx >= 114 && count <= 4) {
            return new Response(
              JSON.stringify({
                error: "AI_UPSTREAM_ERROR",
                status: 503,
                reason: "gemini-3.5-flash-lite: 503 (padat)",
              }),
              { status: 503, headers: { "Content-Type": "application/json" } }
            );
          }

          return new Response(
            JSON.stringify({
              documentLanguage: "id",
              detectedProperNouns: [],
              bab1StartIndex: 1,
              paragraphDecisions: payload.paragraphs.slice(0, 1).map((p) => ({
                index: p.index,
                role: p.index === 1 ? "heading1" : "body",
                italicTerms: p.index > 1 ? ["cloud"] : [],
              })),
              editorialWarnings: [],
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };

        const ovRes = await analyzeDocumentWithAi(
          ovFile,
          ovBlocks,
          (ev) => ovProgress.push(ev),
          idSkripsiRule,
          { cooldownMs: 25 }
        );
        assert.equal(ovRes.source, "ai");
        assert.equal(ovRes.batchesTotal, 6, `Expected 6 Pass 2 batches for 202 paras (<=38/batch); got ${ovRes.batchesTotal}`);
        assert.equal(
          ovRes.batchesCompleted,
          6,
          `503 overload recovery sweep must recover all 6/6 batches; got ${ovRes.batchesCompleted}/${ovRes.batchesTotal}, reason=${ovRes.fallbackReason}`
        );
        assert.equal(ovRes.fallbackOccurred, false, "Full 6/6 recovery must clear transient fallbackOccurred");
        assert.equal(ovRes.fallbackReason, undefined, "Full 6/6 recovery must not leave stale 503 failure reasons");
        assert.ok(
          ovProgress.some((e) => e.phase === "cooldown" && /kepadatan server|Server AI padat/i.test(e.message ?? "")),
          `Expected live server-overload recovery progress message; got ${JSON.stringify(ovProgress)}`
        );
      } finally {
        globalThis.fetch = prevFetchOv;
      }
    }

    // Case J: Multi-Key Proactive Round-Robin Distribution + 503 Key Rotation (GEMINI_API_KEYS with multiple keys)
    {
      const prevKeyJ = process.env.GEMINI_API_KEY;
      const prevKeysJ = process.env.GEMINI_API_KEYS;
      const prevModelJ = process.env.GEMINI_MODEL;
      const prevTierJ = process.env.GEMINI_API_TIER;
      const prevStructuralJ = process.env.GEMINI_STRUCTURAL_MODEL;
      const prevBatchJ = process.env.GEMINI_BATCH_MODEL;
      const prevFetchJ = globalThis.fetch;
      try {
        modelCooldownUntil.clear();
        // 1. Model-wide 503 MUST NOT rotate keys on the same overloaded model: immediately fail over to gemini-3.8-flash
        process.env.GEMINI_API_KEYS = "AIzaPoolKeyOne11111, AIzaPoolKeyTwo22222";
        delete process.env.GEMINI_API_KEY;
        delete process.env.GEMINI_MODEL;
        delete process.env.GEMINI_API_TIER;
        delete process.env.GEMINI_STRUCTURAL_MODEL;
        process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";

        const pool503Calls = [];
        globalThis.fetch = async (url, init) => {
          const u = String(url);
          const usedKey = init?.headers?.["x-goog-api-key"] ?? "";
          pool503Calls.push({ url: u, usedKey });
          if (u.includes("gemini-3.5-flash-lite")) {
            return new Response(
              JSON.stringify({ error: { status: "UNAVAILABLE", message: "High demand on lite" } }),
              { status: 503 }
            );
          }
          return new Response(
            JSON.stringify({
              candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: null, paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }], editorialWarnings: [] }) }] } }],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };
        const resPool503 = await aiAnalyzePost(
          new Request("http://localhost/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.20" },
            body: JSON.stringify({
              mode: "pass2-audit",
              paragraphs: [{ index: 0, text: "Uji failover 503 lintas model.", localRole: "body" }],
            }),
          })
        );
        assert.equal(resPool503.status, 200);
        const jsonPool503 = await resPool503.json();
        assert.equal(pool503Calls.length, 2);
        assert.ok(pool503Calls[0].url.includes("gemini-3.5-flash-lite"));
        assert.ok(pool503Calls[1].url.includes("gemini-3.7-flash"));
        assert.equal(jsonPool503.modelUsed, "gemini-3.7-flash");
        assert.equal(jsonPool503.keyCount, 2);
        modelCooldownUntil.clear();

        // 2. Client-level proactive round-robin across 4+ keys: Pass 1 -> key#0, Pass 2 batches -> key#1, key#2, key#3, key#0
        const rrZip = new JSZip();
        rrZip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`);
        rrZip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
        rrZip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`);
        const rrParts = [`<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>`, `<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`];
        for (let i = 0; i < 160; i++) {
          rrParts.push(`<w:p><w:r><w:t>Paragraf uji distribusi key ke-${i + 1} pada dokumen.</w:t></w:r></w:p>`);
        }
        rrZip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${rrParts.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`);
        const rrFile = new File([await rrZip.generateAsync({ type: "nodebuffer" })], "rr-4keys.docx", { type: DOCX_MIME });
        const rrBlocks = await classifyDocxBlocksForAnalysis(rrFile, idSkripsiRule);

        const rrKeyHistory = [];
        globalThis.fetch = async (_url, init) => {
          const payload = JSON.parse(String(init?.body ?? "{}"));
          const sentKeyIdx = typeof payload.preferredKeyIndex === "number" ? payload.preferredKeyIndex : 0;
          rrKeyHistory.push({ mode: payload.mode, keyIdx: sentKeyIdx });
          if (payload.mode === "pass1-map") {
            return new Response(
              JSON.stringify({
                documentMap: { documentLanguage: "id", coverRange: [0, 0], frontMatterRange: null, tocRange: null, bab1StartIndex: 1, bibliographyHeadingIndex: null, appendixHeadingIndex: null, chapterIndices: [1], detectedProperNouns: [] },
                requestedModel: "gemini-3.5-flash-lite",
                modelUsed: "gemini-3.5-flash-lite",
                winningModel: "gemini-3.5-flash-lite",
                activeKeyIndex: sentKeyIdx,
                keyCount: 4,
                fallbackOccurred: false,
                source: "ai",
              }),
              { status: 200, headers: { "Content-Type": "application/json" } }
            );
          }
          return new Response(
            JSON.stringify({
              documentLanguage: "id",
              detectedProperNouns: [],
              bab1StartIndex: 1,
              paragraphDecisions: [],
              editorialWarnings: [],
              requestedModel: "gemini-3.5-flash-lite",
              modelUsed: "gemini-3.5-flash-lite",
              winningModel: "gemini-3.5-flash-lite",
              activeKeyIndex: sentKeyIdx,
              keyCount: 4,
              fallbackOccurred: false,
              source: "ai",
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };
        const rrRes = await analyzeDocumentWithAi(rrFile, rrBlocks, undefined, idSkripsiRule);
        assert.equal(rrRes.source, "ai");
        assert.equal(rrRes.batchesCompleted, rrRes.batchesTotal);
        assert.deepEqual(
          rrKeyHistory.map((h) => h.keyIdx),
          [0, 1, 2, 3, 0, 1],
          `Proactive round-robin must spread Pass 1 + 5 Pass 2 batches cleanly across 4 keys; got ${JSON.stringify(rrKeyHistory)}`
        );

        // 3. Per-key 429 pool rotation on gemini-3.5-flash-lite (up to MAX_KEY_ROTATIONS_PER_MODEL=3 -> tests Keys #1..#4 before moving)
        // succeeds cleanly on Key #4 on the same model cleanly on Google AI Studio
        process.env.GEMINI_API_KEYS = "AQ.QuotaKeyOne11111, AQ.QuotaKeyTwo22222, AQ.QuotaKeyThree333, AQ.HealthyKeyFour444";
        delete process.env.GEMINI_API_KEY;
        process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";

        const sweepUrls = [];
        globalThis.fetch = async (url, init) => {
          const u = String(url);
          const xKey = init?.headers?.["x-goog-api-key"] ?? "";
          sweepUrls.push({ url: u, xKey });
          if (xKey === "AQ.QuotaKeyOne11111" || xKey === "AQ.QuotaKeyTwo22222" || xKey === "AQ.QuotaKeyThree333") {
            return new Response(
              JSON.stringify({
                error: {
                  code: 429,
                  status: "RESOURCE_EXHAUSTED",
                  message: "Quota exhausted on key",
                },
              }),
              { status: 429 }
            );
          }
          return new Response(
            JSON.stringify({
              candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: null, paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }], editorialWarnings: [] }) }] } }],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };
        const resSweepAllKeys = await aiAnalyzePost(
          new Request("http://localhost/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.21" },
            body: JSON.stringify({
              mode: "pass2-audit",
              paragraphs: [{ index: 0, text: "Uji sweep 429 maksimal 3 rotasi key pada model.", localRole: "body" }],
            }),
          })
        );
        assert.equal(resSweepAllKeys.status, 200);
        const jsonSweep = await resSweepAllKeys.json();
        assert.equal(jsonSweep.modelUsed, "gemini-3.5-flash-lite");
        assert.equal(jsonSweep.activeKeyIndex, 3);
        assert.equal(
          sweepUrls.every((c) => c.url.includes("gemini-3.5-flash-lite")),
          true,
          `429 key rotation must stay on gemini-3.5-flash-lite through Key #4 (1 + 3 rotations); got ${JSON.stringify(sweepUrls)}`
        );

        // 4. 503 on gemini-3.5-flash-lite immediately moves to gemini-3.8-flash without key loop & without poisoning exhaustedModels as 429
        modelCooldownUntil.clear();
        process.env.GEMINI_API_KEYS = "AIzaMix503KeyOne111, AIzaMix503KeyTwo222, AIzaMix429KeyThree33";
        delete process.env.GEMINI_API_KEY;
        process.env.GEMINI_BATCH_MODEL = "gemini-3.5-flash-lite";

        const mixCalls = [];
        globalThis.fetch = async (url, init) => {
          const u = String(url);
          const xKey = init?.headers?.["x-goog-api-key"] ?? "";
          mixCalls.push({ url: u, xKey });
          if (u.includes("gemini-3.5-flash-lite")) {
            return new Response(
              JSON.stringify({ error: { status: "UNAVAILABLE", message: "Lite temporarily overloaded" } }),
              { status: 503 }
            );
          }
          return new Response(
            JSON.stringify({
              candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: null, paragraphDecisions: [{ index: 0, role: "body", italicTerms: [] }], editorialWarnings: [] }) }] } }],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };
        const resMixed503429 = await aiAnalyzePost(
          new Request("http://localhost/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.2.22" },
            body: JSON.stringify({
              mode: "pass2-audit",
              paragraphs: [{ index: 0, text: "Uji failover 503 tidak meracuni exhaustedModels.", localRole: "body" }],
            }),
          })
        );
        assert.equal(resMixed503429.status, 200);
        const jsonMixed = await resMixed503429.json();
        assert.equal(jsonMixed.modelUsed, "gemini-3.7-flash");
        assert.equal(mixCalls.filter((c) => c.url.includes("gemini-3.5-flash-lite")).length, 1, "503 must NOT try multiple keys on overloaded model");
        assert.equal(
          jsonMixed.exhaustedModels.includes("gemini-3.5-flash-lite"),
          false,
          `503 on gemini-3.5-flash-lite must NOT poison exhaustedModels as 429; got ${JSON.stringify(jsonMixed.exhaustedModels)}`
        );
      } finally {
        modelCooldownUntil.clear();
        globalThis.fetch = prevFetchJ;
        if (prevKeyJ === undefined) delete process.env.GEMINI_API_KEY;
        else process.env.GEMINI_API_KEY = prevKeyJ;
        if (prevKeysJ === undefined) delete process.env.GEMINI_API_KEYS;
        else process.env.GEMINI_API_KEYS = prevKeysJ;
        if (prevModelJ === undefined) delete process.env.GEMINI_MODEL;
        else process.env.GEMINI_MODEL = prevModelJ;
        if (prevTierJ === undefined) delete process.env.GEMINI_API_TIER;
        else process.env.GEMINI_API_TIER = prevTierJ;
        if (prevStructuralJ === undefined) delete process.env.GEMINI_STRUCTURAL_MODEL;
        else process.env.GEMINI_STRUCTURAL_MODEL = prevStructuralJ;
        if (prevBatchJ === undefined) delete process.env.GEMINI_BATCH_MODEL;
        else process.env.GEMINI_BATCH_MODEL = prevBatchJ;
      }
    }

    // Case K: Arabic Chapter Numbering (BAB 1..BAB 20 -> BAB I..BAB XX) + Front-Matter Footer PAGE \* roman (cached ii)
    {
      const romanFixZip = new JSZip();
      romanFixZip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
      );
      romanFixZip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
      );
      romanFixZip.file(
        "word/styles.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
      );
      romanFixZip.file(
        "word/document.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
          `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>SISTEM INFORMASI AKADEMIK</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>Tahun 2025</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>` +
          `<w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="7938"/></w:tabs></w:pPr><w:r><w:t>BAB 1</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>2</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="7938"/></w:tabs></w:pPr><w:hyperlink w:anchor="_Toc12"><w:r><w:t>BAB 12 PENUTUP</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>85</w:t></w:r></w:hyperlink></w:p>` +
          `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="7938"/></w:tabs></w:pPr><w:r><w:t>12.3 Evaluasi Akhir</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>86</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1.1 Latar Belakang</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>Bab 1 membahas </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>Bab </w:t></w:r><w:r><w:t>2–6</w:t></w:r><w:r><w:t> dan Bab 7-8, sedangkan Bab 9.1, Bab 9.2–9.3, dan Bab 10.1–10.3 dalam 12 bab tidak berubah serta merujuk BAB 12.</w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr><w:t>-- BAB 1 SQL comment and Bab 2–6 must remain untouched</w:t></w:r></w:p>` +
          `<w:tbl><w:tr><w:tc><w:p><w:r><w:t>BAB 1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Bab </w:t></w:r><w:r><w:t>2–6</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>BAB 12 &amp; Bab 9.1</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB </w:t></w:r><w:r><w:t>12</w:t></w:r><w:r><w:t> PENUTUP</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>12.3 Evaluasi Akhir</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr><w:r><w:t>Ringkasan akhir.</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
          `<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="2268" w:right="2268" w:bottom="1701" w:left="1701"/></w:sectPr>` +
          `</w:body></w:document>`
      );

      const rfFile = new File([await romanFixZip.generateAsync({ type: "nodebuffer" })], "roman-bab-footer.docx", { type: DOCX_MIME });
      for (const mode of ["standard", "default", "ai"]) {
        const fixedRfBlob = await autoFixDocx(
          rfFile,
          idSkripsiRule,
          mode === "default" ? undefined : { mode }
        );
        const rfZip = await JSZip.loadAsync(await fixedRfBlob.arrayBuffer());
        const rfDoc = parser.parseFromString(await rfZip.file("word/document.xml").async("text"), "application/xml");
        const rfBody = rfDoc.getElementsByTagNameNS(W_NS, "body")[0];
        const rfPs = directChildren(rfBody, "p").map((p) => getParaText(p));

        // 1. Headings, TOC, inline body (incl. split-run ranges), and table cells convert cleanly while sub-chapters, '12 bab', and SQL stay untouched
        assert.ok(rfPs.includes("BAB I PENDAHULUAN"), `${mode}: BAB 1 heading must convert to BAB I PENDAHULUAN`);
        assert.ok(rfPs.includes("BAB XII PENUTUP"), `${mode}: split-run BAB 12 heading must convert to BAB XII PENUTUP`);
        assert.ok(rfPs.some((t) => /^BAB I(?:\s+2|\s*)$/.test(t) || t === "BAB I2"), `${mode}: TOC 'BAB 1' + tab + '2' must convert to BAB I without eating page '2': ${JSON.stringify(rfPs)}`);
        assert.ok(rfPs.some((t) => t.startsWith("BAB XII PENUTUP")), `${mode}: hyperlinked TOC BAB 12 PENUTUP must convert to BAB XII PENUTUP`);
        assert.ok(rfPs.includes("1.1 Latar Belakang"), `${mode}: sub-chapter 1.1 must stay untouched`);
        assert.ok(rfPs.includes("12.3 Evaluasi Akhir"), `${mode}: sub-chapter 12.3 must stay untouched`);
        assert.ok(
          rfPs.includes("Bab I membahas Bab II–VI dan Bab VII-VIII, sedangkan Bab 9.1, Bab 9.2–9.3, dan Bab 10.1–10.3 dalam 12 bab tidak berubah serta merujuk BAB XII."),
          `${mode}: inline Bab 1 / split Bab 2–6 / Bab 7-8 / BAB 12 must convert with original case/dash while keeping Bab 9.1/9.2–9.3/10.1–10.3 and '12 bab' untouched; got ${JSON.stringify(rfPs)}`
        );
        assert.ok(
          rfPs.includes("-- BAB 1 SQL comment and Bab 2–6 must remain untouched"),
          `${mode}: SQL code block must NEVER be modified`
        );
        const rfTbl = rfDoc.getElementsByTagNameNS(W_NS, "tbl")[0];
        const tblCellTexts = Array.from(rfTbl.getElementsByTagNameNS(W_NS, "tc")).map((tc) => getParaText(directChild(tc, "p")));
        assert.deepEqual(
          tblCellTexts,
          ["BAB I", "Bab II–VI", "BAB XII & Bab 9.1"],
          `${mode}: table cells (including split-run ranges) must convert BAB 1/Bab 2–6/BAB 12 while keeping Bab 9.1 untouched; got ${JSON.stringify(tblCellTexts)}`
        );

        // Verify exact <w:tab/> separation remained intact on TOC BAB I -> page 2
        const tocBab1Node = directChildren(rfBody, "p").find((p) => {
          const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r"));
          return runs.some((r) => getParaText(r).trim() === "BAB I");
        });
        assert.ok(tocBab1Node, `${mode}: TOC 'BAB I' run + tab + '2' structure must remain cleanly separated`);

        const rfSectPrs = Array.from(rfDoc.getElementsByTagNameNS(W_NS, "sectPr"));
        if (mode === "standard") {
          assert.equal(rfSectPrs.length, 2, "Mode Standar must preserve the input's existing 2 sectPr sections");
          continue;
        }

        // 2. Front-matter Roman footer XML + w:dirty="true" + settings updateFields + Cover pgNumType + Landscape decimal continuity
        assert.equal(rfSectPrs.length, 4, `${mode}: Expected 4 sections (Cover, Front, Body portrait, Landscape), got ${rfSectPrs.length}`);

        const rfSettingsText = await rfZip.file("word/settings.xml")?.async("text");
        assert.ok(rfSettingsText && /<w:updateFields[^>]*w:val="true"/.test(rfSettingsText), `${mode}: word/settings.xml must set <w:updateFields w:val="true"/>`);

        const coverPnt = directChild(rfSectPrs[0], "pgNumType");
        assert.ok(directChild(rfSectPrs[0], "titlePg"), `${mode}: Cover must set <w:titlePg/>`);
        assert.equal(attrW(coverPnt, "fmt"), "lowerRoman", `${mode}: Cover pgNumType must be lowerRoman`);
        assert.equal(attrW(coverPnt, "start"), "1", `${mode}: Cover pgNumType must have start="1"`);
        assert.equal(directChildren(rfSectPrs[0], "footerReference").length, 0, `${mode}: Cover must stay unnumbered (no footerReference)`);

        const frontPnt = directChild(rfSectPrs[1], "pgNumType");
        assert.equal(attrW(frontPnt, "fmt"), "lowerRoman");
        assert.equal(attrW(frontPnt, "start"), "2");

        const rfRelsXml = parser.parseFromString(await rfZip.file("word/_rels/document.xml.rels").async("text"), "application/xml");
        const rfRelMap = new Map();
        for (const r of rfRelsXml.getElementsByTagName("Relationship")) {
          rfRelMap.set(r.getAttribute("Id"), r.getAttribute("Target"));
        }
        const frontFtrRef = directChild(rfSectPrs[1], "footerReference");
        const frontFtrTarget = rfRelMap.get(frontFtrRef.getAttributeNS(R_NS, "id") ?? frontFtrRef.getAttribute("r:id"));
        const frontFtrXmlText = await rfZip.file(`word/${frontFtrTarget}`).async("text");
        const frontFtrDoc = parser.parseFromString(frontFtrXmlText, "application/xml");
        const instrNodes = Array.from(frontFtrDoc.getElementsByTagNameNS(W_NS, "instrText")).map((n) => n.textContent ?? "");
        const cachedTNodes = Array.from(frontFtrDoc.getElementsByTagNameNS(W_NS, "t")).map((n) => n.textContent ?? "");
        assert.ok(
          instrNodes.some((txt) => /PAGE\s+\\\*\s+roman/i.test(txt)),
          `${mode}: Front-matter footer instrText must specify PAGE \\* roman; got ${JSON.stringify(instrNodes)}`
        );
        assert.ok(
          cachedTNodes.includes("ii"),
          `${mode}: Front-matter footer cached <w:t> must be 'ii' matching start='2'; got ${JSON.stringify(cachedTNodes)}`
        );
        const frontBeginFld = Array.from(frontFtrDoc.getElementsByTagNameNS(W_NS, "fldChar")).find(
          (fc) => attrW(fc, "fldCharType") === "begin"
        );
        assert.equal(attrW(frontBeginFld, "dirty"), "true", `${mode}: Front footer begin fldChar must set w:dirty="true"`);

        const bodyFtrRef = directChild(rfSectPrs[2], "footerReference");
        const bodyFtrTarget = rfRelMap.get(bodyFtrRef.getAttributeNS(R_NS, "id") ?? bodyFtrRef.getAttribute("r:id"));
        const bodyFtrDoc = parser.parseFromString(await rfZip.file(`word/${bodyFtrTarget}`).async("text"), "application/xml");
        const bodyBeginFld = Array.from(bodyFtrDoc.getElementsByTagNameNS(W_NS, "fldChar")).find(
          (fc) => attrW(fc, "fldCharType") === "begin"
        );
        assert.equal(attrW(bodyBeginFld, "dirty"), "true", `${mode}: Body footer begin fldChar must set w:dirty="true"`);

        const bodyPnt = directChild(rfSectPrs[2], "pgNumType");
        assert.equal(attrW(bodyPnt, "fmt"), "decimal");
        assert.equal(attrW(bodyPnt, "start"), "1");

        const landPnt = directChild(rfSectPrs[3], "pgNumType");
        assert.equal(attrW(landPnt, "fmt"), "decimal", `${mode}: Landscape section must keep decimal numbering`);
        assert.equal(attrW(landPnt, "start"), null, `${mode}: Landscape continuation section must remain continuous (no start reset)`);
      }
    }

    // Case L: Existing Italic Protection & Skipping Fully-Italicized Captions/Paragraphs during AI EYD Formatting
    {
      const italicProtZip = new JSZip();
      italicProtZip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
      );
      italicProtZip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
      );
      italicProtZip.file(
        "word/styles.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
      );
      italicProtZip.file(
        "word/document.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t xml:space="preserve">Proses </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>cutting</w:t></w:r><w:r><w:t xml:space="preserve"> dipantau lewat dashboard operator.</w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Software quality assurance menjadi komponen penting pada machine learning.</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t xml:space="preserve">Tabel 4.1 Jadwal proses </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>cutting</w:t></w:r><w:r><w:t xml:space="preserve"> harian CNC.</w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Gambar 2.1 Ilustrasi sistem cutting dan dashboard otomatis.</w:t></w:r></w:p>` +
          `<w:p><w:r><w:rPr><w:i/></w:rPr><w:t>Tabel 5.2 Rekap workflow monitoring produksi.</w:t></w:r></w:p>` +
          `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
          `</w:body></w:document>`
      );

      const ipFile = new File([await italicProtZip.generateAsync({ type: "nodebuffer" })], "italic-protection.docx", { type: DOCX_MIME });
      const fixedIpBlob = await autoFixDocx(ipFile, idSkripsiRule, {
        mode: "ai",
        aiAnalysis: {
          documentLanguage: "id",
          detectedProperNouns: [],
          bab1StartIndex: 0,
          roleSuggestions: [],
          source: "ai",
          paragraphDecisions: [
            { index: 1, role: "body", italicTerms: ["cutting", "dashboard"] },
            { index: 2, role: "body", italicTerms: ["software quality assurance", "machine learning"] },
            { index: 3, role: "caption", italicTerms: ["cutting"] },
            { index: 4, role: "caption", italicTerms: ["cutting", "dashboard"] },
            { index: 5, role: "caption", italicTerms: ["workflow", "monitoring"] },
          ],
        },
      });
      const ipZip = await JSZip.loadAsync(await fixedIpBlob.arrayBuffer());
      const ipDoc = parser.parseFromString(await ipZip.file("word/document.xml").async("text"), "application/xml");
      const ipPs = directChildren(ipDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");

      const isRunItalicOn = (r) => {
        const iEl = directChild(directChild(r, "rPr"), "i");
        return Boolean(iEl && attrW(iEl, "val") !== "0" && attrW(iEl, "val") !== "false");
      };

      // Body with existing italic 'cutting' keeps <w:i/> on 'cutting' AND italicizes 'dashboard'
      const bodyCuttingP = ipPs.find((p) => getParaText(p).includes("dipantau lewat dashboard"));
      assert.ok(bodyCuttingP, "Body paragraph with existing italic 'cutting' missing");
      const bodyCuttingRuns = directChildren(bodyCuttingP, "r");
      assert.ok(
        bodyCuttingRuns.some((r) => getParaText(r) === "cutting" && isRunItalicOn(r)),
        `Pre-existing italic run 'cutting' must NEVER be stripped in body: ${JSON.stringify(bodyCuttingRuns.map((r) => [getParaText(r), isRunItalicOn(r)]))}`
      );
      assert.ok(
        bodyCuttingRuns.some((r) => getParaText(r).trim() === "dashboard" && isRunItalicOn(r)),
        "Unitalicized AI foreign term 'dashboard' must still be italicized"
      );

      // Fully italicized body paragraph must keep a single <w:i/> run without splitting
      const fullItalicBodyP = ipPs.find((p) => getParaText(p).includes("Software quality assurance"));
      assert.ok(fullItalicBodyP);
      const fullBodyRuns = directChildren(fullItalicBodyP, "r").filter((r) => getParaText(r).trim().length > 0);
      assert.equal(fullBodyRuns.length, 1, `Fully-italicized body paragraph must NOT be split by EYD: got ${fullBodyRuns.length} runs`);
      assert.equal(isRunItalicOn(fullBodyRuns[0]), true, "Fully-italicized body paragraph must stay italic");

      // Caption with pre-existing italic 'cutting' must NOT lose <w:i/> on 'cutting'
      const capCuttingP = ipPs.find((p) => getParaText(p).startsWith("Tabel 4.1"));
      assert.ok(capCuttingP);
      const capCuttingRuns = directChildren(capCuttingP, "r");
      assert.ok(
        capCuttingRuns.some((r) => getParaText(r) === "cutting" && isRunItalicOn(r)),
        `Pre-existing italic run 'cutting' inside caption Tabel 4.1 must NOT be stripped: ${JSON.stringify(capCuttingRuns.map((r) => [getParaText(r), isRunItalicOn(r)]))}`
      );

      // Already fully-italicized Gambar & Tabel captions must NOT be stripped or split by EYD
      for (const prefix of ["Gambar 2.1", "Tabel 5.2"]) {
        const capFullP = ipPs.find((p) => getParaText(p).startsWith(prefix));
        assert.ok(capFullP, `Missing fully-italicized caption ${prefix}`);
        const runs = directChildren(capFullP, "r").filter((r) => getParaText(r).trim().length > 0);
        assert.equal(runs.length, 1, `Already fully-italicized caption '${prefix}' must skip EYD run-splitting; got ${runs.length} runs`);
        assert.equal(isRunItalicOn(runs[0]), true, `Already fully-italicized caption '${prefix}' must keep <w:i/> intact`);
      }
    }

    // Case M: Preview Section-to-Page Pagination Mapping (dense DAFTAR ISI -> BAB I -> BAB II 2.2-2.5 decimal, never Roman iv)
    {
      const tocLinesXml = [];
      for (let tIdx = 1; tIdx <= 38; tIdx++) {
        const label =
          tIdx === 1
            ? "BAB 1 PENDAHULUAN"
            : tIdx === 2
              ? "1.1 Latar Belakang"
              : tIdx === 20
                ? "BAB 2 TINJAUAN PUSTAKA"
                : tIdx === 30
                  ? "2.2 Deskripsi Sistem"
                  : tIdx === 35
                    ? "2.5 Kesimpulan Teori"
                    : `Subbagian Daftar Isi ${tIdx}`;
        tocLinesXml.push(
          `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="7938"/></w:tabs></w:pPr>` +
            `<w:r><w:t>${label}</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>${Math.ceil(tIdx / 8)}</w:t></w:r></w:p>`
        );
      }

      const previewSyncZip = new JSZip();
      previewSyncZip.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
      );
      previewSyncZip.file(
        "_rels/.rels",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
      );
      previewSyncZip.file(
        "word/styles.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
      );
      previewSyncZip.file(
        "word/document.xml",
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
          `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>Tahun 2025</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>` +
          tocLinesXml.join("") +
          `<w:p><w:r><w:t>DAFTAR GAMBAR</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>` +
          `<w:p><w:r><w:t>Gambar 1.1 Diagram Arsitektur\t1</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>1.1 Latar Belakang</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>Paragraf pembuka penelitian pada bab pertama.</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB 2 TINJAUAN PUSTAKA</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2.2 Deskripsi Sistem</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>2.5 Ringkasan</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr><w:r><w:t>Akhir tinjauan pustaka sebelum lampiran landscape.</w:t></w:r></w:p>` +
          `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>` +
          `<w:p><w:r><w:t>Tabel lampiran data evaluasi.</w:t></w:r></w:p>` +
          `<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="2268" w:right="2268" w:bottom="1701" w:left="1701"/></w:sectPr>` +
          `</w:body></w:document>`
      );

      const psFile = new File([await previewSyncZip.generateAsync({ type: "nodebuffer" })], "preview-bab2-sync.docx", { type: DOCX_MIME });
      const fixedPsBlob = await autoFixDocx(psFile, idSkripsiRule, { mode: "ai" });
      const psPlan = await extractDocxPaginationPlan(fixedPsBlob);

      // 1. Verify OOXML <w:sectPr> boundaries: paragraph carrying sectPr stays in preceding section, never applied to content after it
      assert.equal(psPlan.sections.length, 4, `Expected 4 OOXML sections (Cover, Front, Body portrait, Landscape), got ${psPlan.sections.length}`);
      assert.equal(psPlan.sections[0].titlePg, true);
      assert.equal(psPlan.sections[1].pgNumFmt, "lowerRoman");
      assert.equal(psPlan.sections[1].pgNumStart, 2);
      assert.equal(psPlan.sections[2].pgNumFmt, "decimal");
      assert.equal(psPlan.sections[2].pgNumStart, 1);
      assert.equal(psPlan.sections[3].pgNumFmt, "decimal");
      assert.equal(psPlan.sections[3].pgNumStart, null);

      const beforeLampiranAnchor = psPlan.paragraphAnchors.find((a) =>
        a.textNorm.includes("Akhir tinjauan pustaka sebelum lampiran landscape")
      );
      const lampiranAnchor = psPlan.paragraphAnchors.find((a) => a.textNorm === "LAMPIRAN");
      assert.equal(beforeLampiranAnchor?.sectionIndex, 2, "Paragraph carrying <w:sectPr> must keep preceding sectionIndex 2");
      assert.equal(lampiranAnchor?.sectionIndex, 3, "Content after <w:sectPr> must advance to sectionIndex 3");

      // 2. Simulate rendered docx-preview DOM sections (dense 38-item DAFTAR ISI on one section -> DAFTAR GAMBAR -> BAB I -> BAB II 2.2-2.5 -> LAMPIRAN)
      const tocDomHtml = Array.from({ length: 38 }, (_unused, idx) => {
        const num = idx + 1;
        const label =
          num === 1
            ? "BAB I PENDAHULUAN"
            : num === 2
              ? "1.1 Latar Belakang"
              : num === 20
                ? "BAB II TINJAUAN PUSTAKA"
                : num === 30
                  ? "2.2 Deskripsi Sistem"
                  : num === 35
                    ? "2.5 Kesimpulan Teori"
                    : `Subbagian Daftar Isi ${num}`;
        return `<p>${label}<span data-docx-tab-leader="dot">\t</span><span>${Math.ceil(num / 8)}</span></p>`;
      }).join("");

      const mockDomXml =
        `<div class="docx-wrapper">` +
        `<section class="docx"><article><p>SKRIPSI</p><p>Tahun 2025</p></article></section>` +
        `<section class="docx"><article><p>DAFTAR ISI</p>${tocDomHtml}</article><footer><p><span>ii</span></p></footer></section>` +
        `<section class="docx"><article><p>DAFTAR GAMBAR</p><p>Gambar 1.1 Diagram Arsitektur 1</p></article><footer><p><span>ii</span></p></footer></section>` +
        `<section class="docx"><article><p>BAB I PENDAHULUAN</p><p>1.1 Latar Belakang</p><p>Paragraf pembuka penelitian pada bab pertama.</p></article><footer><p><span>1</span></p></footer></section>` +
        `<section class="docx"><article><p>BAB II TINJAUAN PUSTAKA</p><p>2.2 Deskripsi Sistem</p><p>2.5 Ringkasan</p><p>Akhir tinjauan pustaka sebelum lampiran landscape.</p></article><footer><p><span>1</span></p></footer></section>` +
        `<section class="docx"><article><p>LAMPIRAN</p><p>Tabel lampiran data evaluasi.</p></article><footer><p><span>1</span></p></footer></section>` +
        `</div>`;

      const mockWrapper = parser.parseFromString(mockDomXml, "application/xml").documentElement;
      const renderedSecs = Array.from(mockWrapper.childNodes).filter(
        (n) => n.nodeType === 1 && n.tagName.toLowerCase() === "section"
      );

      const mappedIndices = mapRenderedSectionsToOoxmlIndex(renderedSecs, psPlan);
      assert.deepEqual(
        mappedIndices,
        [0, 1, 1, 2, 2, 3],
        `Preview section mapping must advance out of Front (1) at BAB I into Body (2) and Landscape (3); got ${JSON.stringify(mappedIndices)}`
      );

      const domPlacements = applyResolvedPageNumbersToDom(mockWrapper, psPlan);
      assert.deepEqual(
        domPlacements.map((p) => p.label),
        ["", "ii", "iii", "1", "2", "3"],
        `Preview footer labels must reset at BAB I -> 1, render BAB II (2.2-2.5) as '2' (NEVER 'iv'), and continue landscape as '3'; got ${JSON.stringify(domPlacements.map((p) => p.label))}`
      );
      const renderedFooters = renderedSecs.map((sec) => {
        const f = sec.getElementsByTagName("footer")[0];
        return f ? (f.textContent ?? "").trim() : "";
      });
      assert.deepEqual(
        renderedFooters,
        ["", "ii", "iii", "1", "2", "3"],
        `DOM <footer> elements must contain patched labels ['', 'ii', 'iii', '1', '2', '3']; got ${JSON.stringify(renderedFooters)}`
      );

      // 3. Verify Arabic 'BAB 1' vs Roman 'BAB I' chapter detection excludes static TOC lines
      const fallbackCheckDoc = parser.parseFromString(
        `<div>` +
          `<section><article><p>DAFTAR ISI</p><p>BAB 1 PENDAHULUAN<span>\u2003</span><span>1</span></p><p><a>BAB I TINJAUAN</a></p></article></section>` +
          `<section><article><p>BAB 1 PENDAHULUAN</p><p>Uraian isi bab 1.</p></article></section>` +
          `<section><article><p>BAB I PENDAHULUAN</p><p>Uraian isi bab I.</p></article></section>` +
        `</div>`,
        "application/xml"
      ).documentElement;
      const fbSecs = Array.from(fallbackCheckDoc.childNodes).filter((n) => n.nodeType === 1);
      assert.equal(renderedSectionHasBodyChapterOne(fbSecs[0]), false, "TOC entries under DAFTAR ISI (BAB 1 / linked BAB I) must NOT trigger Chapter 1 body detection");
      assert.equal(renderedSectionHasBodyChapterOne(fbSecs[1]), true, "Standalone Arabic 'BAB 1 PENDAHULUAN' must trigger Chapter 1 body detection");
      assert.equal(renderedSectionHasBodyChapterOne(fbSecs[2]), true, "Standalone Roman 'BAB I PENDAHULUAN' must trigger Chapter 1 body detection");
    }
  }

  console.log("Test 19: Shared OOXML section geometry, TOC break suppression, & block-aware pagination planner...");
  {
    const zip = new JSZip();
    const tocBodyParas = [
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>`,
      ...Array.from({ length: 12 }, (_u, idx) => {
        const roman = ["I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII"][idx];
        const pg = idx * 6 + 1;
        return `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8505"/></w:tabs></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>BAB ${roman} TOPIK ${roman}</w:t><w:tab/><w:t>${pg}</w:t></w:r></w:p>`;
      }),
      `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>BAB I</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>LAMPIRAN C</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>79</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="1701" w:header="720" w:footer="720"/><w:pgNumType w:fmt="lowerRoman" w:start="2"/><w:footerReference w:type="default" r:id="rIdF2"/></w:sectPr></w:pPr><w:r><w:t>DAFTAR TABEL ................................................................. iv</w:t></w:r></w:p>`,
    ].join("");

    const bodyDocXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    <w:p><w:r><w:t>HALAMAN JUDUL SKRIPSI</w:t></w:r></w:p>
    <w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="1701"/><w:titlePg/><w:pgNumType w:fmt="lowerRoman" w:start="1"/><w:footerReference w:type="default" r:id="rIdF1"/></w:sectPr></w:pPr><w:r><w:t>Tahun 2026</w:t></w:r></w:p>
    ${tocBodyParas}
    <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:keepNext/><w:pageBreakBefore/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Isi bab pertama.</w:t></w:r></w:p>
    <w:tbl>
      <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>Kolom</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Baris 1</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Baris 2</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:p><w:pPr><w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="1701"/><w:pgNumType w:fmt="decimal" w:start="1"/><w:footerReference w:type="default" r:id="rIdF3"/></w:sectPr></w:pPr><w:r><w:t>Akhir bab kedua sebelum landscape.</w:t></w:r></w:p>
    <w:p><w:r><w:t>LAMPIRAN DIAGRAM LANDSCAPE</w:t></w:r></w:p>
    <w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="850" w:right="850" w:bottom="850" w:left="850" w:footer="567"/><w:pgNumType w:fmt="decimal"/><w:footerReference w:type="default" r:id="rIdF4"/></w:sectPr>
  </w:body>
</w:document>`;

    zip.file("word/document.xml", bodyDocXml);
    zip.file(
      "word/_rels/document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdF1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
  <Relationship Id="rIdF2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer2.xml"/>
  <Relationship Id="rIdF3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer3.xml"/>
  <Relationship Id="rIdF4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer4.xml"/>
</Relationships>`
    );
    const makeFooterXml = (fmt, txt) =>
      `<?xml version="1.0" encoding="UTF-8"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:fldSimple w:instr=" PAGE ${fmt} "><w:r><w:t>${txt}</w:t></w:r></w:fldSimple></w:p></w:ftr>`;
    zip.file("word/footer1.xml", makeFooterXml("\\* roman", "i"));
    zip.file("word/footer2.xml", makeFooterXml("\\* roman", "ii"));
    zip.file("word/footer3.xml", makeFooterXml("", "1"));
    zip.file("word/footer4.xml", makeFooterXml("", "3"));

    const planBuf = await zip.generateAsync({ type: "nodebuffer" });
    const plan19 = await extractDocxPaginationPlan(planBuf);

    // 1. OOXML orientation & margins metadata check
    assert.equal(plan19.sections.length, 4);
    assert.equal(plan19.sections[0].orientation, "portrait");
    assert.equal(plan19.sections[2].orientation, "portrait");
    assert.equal(plan19.sections[3].orientation, "landscape");
    assert.ok(plan19.sections[3].pageWidthMm > 296 && plan19.sections[3].pageHeightMm < 211);
    assert.ok(Math.abs(plan19.sections[3].topMarginMm - 15) < 0.5);
    assert.ok(Math.abs(plan19.sections[3].leftMarginMm - 15) < 0.5);

    // 2. Front-matter guard & bold TOC BAB I exclusion
    assert.equal(isFrontMatterSectionIndex(plan19, 0), true);
    assert.equal(isFrontMatterSectionIndex(plan19, 1), true);
    assert.equal(isFrontMatterSectionIndex(plan19, 2), false);
    assert.equal(isFrontMatterSectionIndex(plan19, 3), false);

    const sec1Anchors = plan19.paragraphAnchors.filter((a) => a.sectionIndex === 1);
    assert.ok(
      sec1Anchors.every((a) => a.isChapterOneHeading !== true),
      "No paragraph inside lowerRoman DAFTAR ISI (even bold 'BAB I') may mark isChapterOneHeading"
    );
    const tblAnchor = plan19.paragraphAnchors.find((a) => a.kind === "tbl");
    assert.equal(tblAnchor?.headerRowCount, 1, "Table header row <w:tblHeader/> must be extracted");
    const bab1Anchor = plan19.paragraphAnchors.find(
      (a) => a.textNorm === "BAB I PENDAHULUAN" && a.sectionIndex === 2
    );
    assert.equal(bab1Anchor?.keepNext, true);
    assert.equal(bab1Anchor?.pageBreakBefore, true);

    // 3. Multi-page sequential front-matter & continuous landscape page numbers
    const multiPagePlacements = computePageNumberPlacements(plan19, [
      { sectionIndex: 0, isContinuationOfPreviousPage: false },
      { sectionIndex: 1, isContinuationOfPreviousPage: false },
      { sectionIndex: 1, isContinuationOfPreviousPage: true },
      { sectionIndex: 1, isContinuationOfPreviousPage: true },
      { sectionIndex: 2, isContinuationOfPreviousPage: false, hasBodyChapterStart: true },
      { sectionIndex: 2, isContinuationOfPreviousPage: true },
      { sectionIndex: 3, isContinuationOfPreviousPage: false },
      { sectionIndex: 3, isContinuationOfPreviousPage: true },
    ]);
    assert.deepEqual(
      multiPagePlacements.map((p) => p.label),
      ["", "ii", "iii", "iv", "1", "2", "3", "4"],
      "Front-matter must stay Roman (ii, iii, iv), reset to 1 at BAB I, and continue Arabic across BAB II & Landscape"
    );

    // 4. Symmetric geometry, full content width (no horizontal shrink), and footer safety margin
    const portGeom1 = resolveSectionPageGeometry(plan19.sections[2], undefined, "footer");
    const portGeomCont = resolveSectionPageGeometry(plan19.sections[2], undefined, "footer");
    assert.deepEqual(portGeom1, portGeomCont, "First and continuation page margins/widths in section must match identically");
    assert.ok(Math.abs(portGeom1.contentWidthMm - 150) < 0.2, "A4 portrait 3cm margins must keep full 150mm width");
    assert.ok(portGeom1.effectiveBottomMarginMm - portGeom1.footerBottomOffsetMm >= 7);

    const landGeom = resolveSectionPageGeometry(plan19.sections[3], undefined, "footer");
    assert.equal(landGeom.orientation, "landscape");
    assert.ok(Math.abs(landGeom.contentWidthMm - 267) < 0.5, "Landscape 1.5cm margins must keep full ~267mm content width");
    assert.ok(landGeom.effectiveBottomMarginMm >= landGeom.footerDistanceMm + 8);

    // 5. False chapter break suppression inside front-matter / TOC / SQL blocks
    assert.equal(
      shouldForcePageBreakBeforeHeading({
        textNorm: "BAB I PENDAHULUAN 1",
        isTocOrLink: true,
        inFrontMatterSection: true,
        inTocZone: true,
        isHeadingOrBold: true,
      }),
      false
    );
    assert.equal(
      shouldForcePageBreakBeforeHeading({
        textNorm: "BAB XII PENUTUP",
        isTocOrLink: false,
        inFrontMatterSection: true,
        inTocZone: true,
        isHeadingOrBold: true,
      }),
      false,
      "Bold TOC BAB heading without link inside DAFTAR ISI must NOT force page break"
    );
    assert.equal(
      shouldForcePageBreakBeforeHeading({
        textNorm: "BAB II TINJAUAN PUSTAKA",
        isTocOrLink: false,
        inFrontMatterSection: false,
        inTocZone: false,
        isHeadingOrBold: true,
      }),
      true
    );
    assert.equal(isMonospaceFontFamily("Consolas, 'Courier New', monospace"), true);
    assert.equal(isMonospaceFontFamily("Times New Roman"), false);

    // 6. Block-aware pagination: heading keepNext, table row split with repeated thead, figure+caption, continuous TOC flow
    const packedHeadingWithTable = planPaginatedBlockGroups(
      [
        { kind: "paragraph", heightPx: 300, marginTopPx: 0, marginBottomPx: 8 },
        { kind: "heading", heightPx: 28, marginTopPx: 10, marginBottomPx: 6, keepNext: true },
        { kind: "heading", heightPx: 24, marginTopPx: 6, marginBottomPx: 6, keepNext: true },
        {
          kind: "table",
          heightPx: 270,
          marginTopPx: 6,
          marginBottomPx: 8,
          tableHeaderHeightPx: 30,
          tableRowHeightsPx: [40, 40, 40, 40, 40, 40],
        },
      ],
      370
    );
    assert.equal(packedHeadingWithTable.length, 2);
    assert.deepEqual(packedHeadingWithTable[0].items.map((it) => it.blockIndex), [0]);
    assert.deepEqual(
      packedHeadingWithTable[1].items.map((it) => it.blockIndex),
      [1, 2, 3],
      "Chained H2+H3 headings must move onto page 2 together with table header+rows"
    );

    const packedSplitTable = planPaginatedBlockGroups(
      [
        {
          kind: "table",
          heightPx: 270,
          marginTopPx: 0,
          marginBottomPx: 0,
          tableHeaderHeightPx: 30,
          tableRowHeightsPx: [40, 40, 40, 40, 40, 40],
        },
      ],
      150
    );
    assert.equal(packedSplitTable.length, 2, "6-row table must split cleanly across 2 pages by whole row");
    assert.deepEqual(packedSplitTable[0].items[0], {
      blockIndex: 0,
      rowRange: [0, 3],
      includeTableHeader: true,
    });
    assert.deepEqual(packedSplitTable[1].items[0], {
      blockIndex: 0,
      rowRange: [3, 6],
      includeTableHeader: true,
    });

    const packedFigureCaption = planPaginatedBlockGroups(
      [
        { kind: "paragraph", heightPx: 250, marginTopPx: 0, marginBottomPx: 8 },
        { kind: "figure", heightPx: 120, marginTopPx: 8, marginBottomPx: 6 },
        { kind: "caption", heightPx: 30, marginTopPx: 4, marginBottomPx: 8, keepWithPrevious: true },
      ],
      390
    );
    assert.equal(packedFigureCaption.length, 2);
    assert.deepEqual(packedFigureCaption[0].items.map((it) => it.blockIndex), [0]);
    assert.deepEqual(
      packedFigureCaption[1].items.map((it) => it.blockIndex),
      [1, 2],
      "Figure and its Gambar caption must move together when caption overflows bottom margin"
    );

    const tocBlocks = Array.from({ length: 50 }, () => ({
      kind: "paragraph",
      heightPx: 18,
      marginTopPx: 0,
      marginBottomPx: 0,
    }));
    const packedToc = planPaginatedBlockGroups(tocBlocks, 400);
    assert.equal(packedToc.length, 3, "50 static TOC rows must flow continuously across 3 full pages instead of tiny fragment pages");
    assert.equal(packedToc[0].items.length, 22);
    assert.equal(packedToc[1].items.length, 22);
    assert.equal(packedToc[2].items.length, 6);
  }

  console.log("Test 20: Rate-limit IP log pruning/cap & AI client AbortSignal guards...");
  {
    // 1. ipRequestLog pruning of stale timestamps + 2000-IP hard cap + 45 req/min limit
    const rateMap = new Map();
    const t0 = 1_000_000;
    for (let i = 0; i < 2050; i++) {
      const res = recordRateLimitAttempt(rateMap, `10.0.${Math.floor(i / 256)}.${i % 256}`, t0 + i, 60_000, 45, 2_000);
      assert.equal(res.allowed, true);
    }
    assert.equal(rateMap.size, 2000, "Tracked IP map must stay capped at MAX_TRACKED_IPS=2000");
    assert.equal(rateMap.has("10.0.0.0"), false, "Oldest IPs must be evicted when cap is exceeded");
    assert.equal(rateMap.has("10.0.8.1"), true, "Newest IPs must remain tracked");

    // Advance past 60s window so expired entries are pruned automatically
    const tAfterWindow = t0 + 120_000;
    const prunedRes = recordRateLimitAttempt(rateMap, "192.168.1.50", tAfterWindow, 60_000, 45, 2_000);
    assert.equal(prunedRes.allowed, true);
    assert.equal(rateMap.size, 1, "All stale IP entries older than windowMs must be pruned cleanly");

    for (let k = 1; k < 45; k++) {
      assert.equal(recordRateLimitAttempt(rateMap, "192.168.1.50", tAfterWindow + k, 60_000, 45, 2_000).allowed, true);
    }
    const blocked = recordRateLimitAttempt(rateMap, "192.168.1.50", tAfterWindow + 45, 60_000, 45, 2_000);
    assert.equal(blocked.allowed, false, "46th request inside window must be rate-limited");
    assert.ok(blocked.retryAfterSec >= 1);

    // 2. analyzeDocumentWithAi must exit immediately with zero fetch calls on pre-aborted AbortSignal
    const abortTestZip = new JSZip();
    abortTestZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Penelitian ini menguji pembatalan otomatis analisis AI secara deterministik pada browser pengguna.</w:t></w:r></w:p></w:body></w:document>`
    );
    const abortBuf = await abortTestZip.generateAsync({ type: "nodebuffer" });
    const abortBlob = new Blob([abortBuf], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const abortBlocks = await classifyDocxBlocksForAnalysis(abortBlob, FORMAT_PRESETS[0]);
    assert.ok(abortBlocks.length >= 1);

    const prevFetch = globalThis.fetch;
    let fetchCalls = 0;
    let observedSignal = null;
    try {
      globalThis.fetch = async (_url, init) => {
        fetchCalls++;
        observedSignal = init?.signal ?? null;
        throw new Error("Should not call fetch when signal is already aborted");
      };
      const preAborted = new AbortController();
      preAborted.abort();
      const preAbortedResult = await analyzeDocumentWithAi(
        abortBlob,
        abortBlocks,
        undefined,
        undefined,
        { signal: preAborted.signal }
      );
      assert.equal(fetchCalls, 0, "Pre-aborted AbortSignal must not initiate any fetch calls");
      assert.equal(preAbortedResult.source, "fallback-local");

      // Also verify mid-cooldown abort rejects timer immediately and forwards AbortSignal to fetch
      const midController = new AbortController();
      fetchCalls = 0;
      observedSignal = null;
      globalThis.fetch = async (_url, init) => {
        fetchCalls++;
        observedSignal = init?.signal ?? null;
        setTimeout(() => midController.abort(), 25);
        return new Response(
          JSON.stringify({ error: "Rate limited", isQuotaWall: true }),
          { status: 429, headers: { "Content-Type": "application/json" } }
        );
      };
      const startMs = Date.now();
      const midAbortedResult = await analyzeDocumentWithAi(
        abortBlob,
        abortBlocks,
        undefined,
        undefined,
        { signal: midController.signal, cooldownMs: 10_000 }
      );
      const elapsedMs = Date.now() - startMs;
      assert.ok(fetchCalls >= 1, "Expected at least one fetch call before mid-cooldown abort");
      assert.ok(observedSignal === midController.signal, "fetch must receive the AbortSignal");
      assert.ok(elapsedMs < 3000, `Mid-cooldown abort must cancel cooldown timer quickly (took ${elapsedMs}ms)`);
      assert.equal(midAbortedResult.source, "fallback-local");
    } finally {
      globalThis.fetch = prevFetch;
    }
  }

  console.log("Test 21: Phase 1 Quick Wins — sortBibliographyAlphabetically, copy-paste cleaner & appliedItalicTerms...");
  {
    // 1. sortBibliographyAlphabetically sorts Kadir, Sommerville, Laudon -> Kadir, Laudon, Sommerville safely
    const bibZip = new JSZip();
    bibZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Mengutip (Sommerville, 2016), (Laudon &amp; Laudon, 2018), dan (Kadir, 2014).</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>
    <w:p><w:r><w:t>Kadir, A. (2014). Pengenalan Sistem Informasi. Yogyakarta: Andi.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Sommerville, I. (2016). Software Engineering. Boston: Pearson.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Laudon, K. C. (2018). Management Information Systems. New York: Pearson.</w:t></w:r></w:p>
    <w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr><w:r><w:t>Catatan penutup daftar pustaka ber-sectPr.</w:t></w:r></w:p>
    <w:p><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Lampiran A Data Pendukung</w:t></w:r></w:p>
  </w:body>
</w:document>`
    );
    const bibBlob = new Blob([await bibZip.generateAsync({ type: "nodebuffer" })], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    const preSortAudit = await auditCitationsAndBibliography(bibBlob);
    assert.ok(preSortAudit.alphabeticalIssues.length >= 1, "Unsorted bibliography must report alphabetical issues");

    const { blob: sortedBlob, movedCount } = await sortBibliographyAlphabetically(bibBlob);
    assert.ok(movedCount >= 2, `Expected movedCount >= 2, got ${movedCount}`);

    const postSortAudit = await auditCitationsAndBibliography(sortedBlob);
    assert.equal(postSortAudit.alphabeticalIssues.length, 0, "Sorted bibliography must have 0 alphabetical issues");

    const sortedZip = await JSZip.loadAsync(await sortedBlob.arrayBuffer());
    const sortedDoc = parser.parseFromString(
      await sortedZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const sortedTexts = Array.from(sortedDoc.getElementsByTagNameNS(W_NS, "p")).map((p) =>
      Array.from(p.getElementsByTagNameNS(W_NS, "t"))
        .map((t) => t.textContent ?? "")
        .join("")
        .trim()
    );
    assert.equal(sortedTexts[2], "DAFTAR PUSTAKA");
    assert.ok(sortedTexts[3].startsWith("Kadir, A."), `Expected Kadir first, got: ${sortedTexts[3]}`);
    assert.ok(sortedTexts[4].startsWith("Laudon, K. C."), `Expected Laudon second, got: ${sortedTexts[4]}`);
    assert.ok(sortedTexts[5].startsWith("Sommerville, I."), `Expected Sommerville third, got: ${sortedTexts[5]}`);
    assert.ok(sortedTexts[6].includes("sectPr"), "Entry with <w:sectPr> must remain untouched in place");
    assert.equal(sortedTexts[7], "LAMPIRAN", "Appendix heading must stay intact after bibliography");

    // 2. Copy-paste cleaner + appliedItalicTerms & SQL/0..N protection
    const pasteZip = new JSZip();
    pasteZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>### 1.1 Latar Belakang</w:t></w:r></w:p>
    <w:p><w:r><w:t>Pengujian fitur **penting** dalam sistem database dan software engineering modern.\u200B\uFEFF</w:t></w:r></w:p>
    <w:p><w:r><w:t>Spasi\u00A0\u00A0\u00A0ganda pada nilai 0..N tetap bersih.</w:t></w:r></w:p>
    <w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr><w:t>SELECT * FROM users WHERE note = '**literal**' AND range = '0..N';</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>`
    );
    const pasteBuf = await pasteZip.generateAsync({ type: "nodebuffer" });
    const pasteFile = new File([pasteBuf], "paste-clean-test.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    // Direct helper assertion + full autoFixDocx stats assertion
    let statsCaptured = null;
    const fixedPasteBlob = await autoFixDocx(pasteFile, FORMAT_PRESETS[0], {
      mode: "standard",
      onStats: (s) => {
        statsCaptured = s;
      },
    });
    assert.ok(statsCaptured, "onStats must fire in Standard Mode as well as AI Mode");
    assert.ok(
      (statsCaptured.pasteArtifactFixedCount ?? 0) >= 4,
      `Expected >= 4 cleaned copy-paste artifacts, got ${statsCaptured.pasteArtifactFixedCount}`
    );

    // Also verify appliedItalicTerms populates (<= 40 unique terms) when EYD foreign italicization runs
    let eydStats = null;
    await autoFixDocx(
      pasteFile,
      { ...FORMAT_PRESETS[0], italicizeForeignTerms: true },
      {
        onStats: (s) => {
          eydStats = s;
        },
      }
    );
    assert.ok(
      eydStats &&
        Array.isArray(eydStats.appliedItalicTerms) &&
        eydStats.appliedItalicTerms.length > 0 &&
        eydStats.appliedItalicTerms.length <= 40,
      `Expected 1..40 appliedItalicTerms in EYD pass, got ${JSON.stringify(eydStats?.appliedItalicTerms)}`
    );

    const outZip = await JSZip.loadAsync(await fixedPasteBlob.arrayBuffer());
    const outDoc = parser.parseFromString(
      await outZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const outParas = Array.from(outDoc.getElementsByTagNameNS(W_NS, "p"));
    const paraTexts = outParas.map((p) =>
      Array.from(p.getElementsByTagNameNS(W_NS, "t"))
        .map((t) => t.textContent ?? "")
        .join("")
    );

    const headingCleaned = paraTexts.find((t) => t.includes("1.1 Latar Belakang"));
    assert.equal(headingCleaned?.trim(), "1.1 Latar Belakang", "Leading '### ' prefix must be stripped cleanly");

    const boldProsePara = outParas[paraTexts.findIndex((t) => t.includes("penting"))];
    assert.ok(boldProsePara, "Target paragraph with converted 'penting' must exist");
    const boldProseText = Array.from(boldProsePara.getElementsByTagNameNS(W_NS, "t"))
      .map((t) => t.textContent ?? "")
      .join("");
    assert.equal(boldProseText.includes("**"), false, "Raw ** markers must be removed in prose");
    assert.equal(boldProseText.includes("\u200B") || boldProseText.includes("\uFEFF"), false, "Zero-width chars must be stripped");
    const hasRealBoldRun = Array.from(boldProsePara.getElementsByTagNameNS(W_NS, "r")).some((r) => {
      const t = Array.from(r.getElementsByTagNameNS(W_NS, "t")).map((n) => n.textContent ?? "").join("");
      const rPr = directChild(r, "rPr");
      return t.includes("penting") && rPr && directChild(rPr, "b") !== null;
    });
    assert.equal(hasRealBoldRun, true, "Converted **penting** run must have real <w:b/> formatting");

    const nbspText = paraTexts.find((t) => t.includes("0..N"));
    assert.ok(nbspText?.includes("Spasi ganda pada nilai 0..N"), `Expected collapsed NBSP and intact '0..N', got: ${nbspText}`);

    const sqlText = paraTexts.find((t) => t.includes("SELECT * FROM users"));
    assert.equal(
      sqlText,
      "SELECT * FROM users WHERE note = '**literal**' AND range = '0..N';",
      "SQL/monospace code block must stay 100% untouched including SELECT * and '**literal**' and 0..N"
    );
    assert.equal(typeof cleanCopyPasteArtifacts, "function");
  }

  console.log("Test 22: Phase 2 — Classic Skripsi chapter-bottom-else-top-right numbering, Preview placement & AI pageBreakBefore override guard...");
  {
    const baseSkripsi = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    assert.ok(baseSkripsi, "Preset skripsi-4433 must exist");
    const classicRule = {
      ...baseSkripsi,
      pageNumbering: {
        ...baseSkripsi.pageNumbering,
        mode: "kampus",
        position: "chapter-bottom-else-top-right",
        suppressCover: true,
        frontMatterRoman: true,
        restartBodyAtOne: true,
      },
    };

    const classicZip = new JSZip();
    classicZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
    );
    classicZip.file(
      "word/_rels/document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`
    );
    classicZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}">
  <w:body>
    <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>SKRIPSI KLASIK PENGUJIAN</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Oleh Andi Pratama</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>PROGRAM STUDI INFORMATIKA</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Tahun 2026</w:t></w:r></w:p>
    <w:p><w:r><w:t>KATA PENGANTAR</w:t></w:r></w:p>
    <w:p><w:r><w:t>Puji syukur penulis panjatkan.</w:t></w:r></w:p>
    <w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB I PENDAHULUAN ..................................................... 1</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB II TINJAUAN PUSTAKA ............................................. 3</w:t></w:r></w:p>
    <w:p><w:r><w:t>DAFTAR PUSTAKA ....................................................... 9</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB 1</w:t></w:r></w:p>
    <w:p><w:r><w:t>PENDAHULUAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Paragraf pembuka penelitian pada bab pertama membahas konteks permasalahan secara mendalam.</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB 2</w:t></w:r></w:p>
    <w:p><w:r><w:t>TINJAUAN PUSTAKA</w:t></w:r></w:p>
    <w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr><w:r><w:t>Landasan teori dibahas sebelum diagram arsitektur landscape pada bab kedua.</w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Diagram Arsitektur Enterprise Landscape</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:pPr><w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr></w:pPr><w:r><w:t>Diagram landscape bagian bab dua.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Penjelasan lanjutan bab kedua setelah halaman landscape tetap menjadi halaman lanjutan.</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB 3 METODE PENELITIAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Metodologi eksperimen dijelaskan terstruktur pada bab ketiga.</w:t></w:r></w:p>
    <w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>
    <w:p><w:r><w:t>Kadir, A. (2014). Pengenalan Sistem Informasi. Yogyakarta: Andi.</w:t></w:r></w:p>
    <w:p><w:r><w:t>LAMPIRAN A</w:t></w:r></w:p>
    <w:p><w:r><w:t>Lampiran berisi instrumen kuesioner penelitian.</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>
  </w:body>
</w:document>`
    );
    const classicBuf = await classicZip.generateAsync({ type: "nodebuffer" });
    const classicFile = new File([classicBuf], "skripsi-klasik.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    const fixedClassicBlob = await autoFixDocx(classicFile, classicRule);
    const outZip = await JSZip.loadAsync(await fixedClassicBlob.arrayBuffer());
    const outDoc = parser.parseFromString(
      await outZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const outRels = parser.parseFromString(
      await outZip.file("word/_rels/document.xml.rels").async("text"),
      "application/xml"
    );
    const outCt = parser.parseFromString(
      await outZip.file("[Content_Types].xml").async("text"),
      "application/xml"
    );
    await checkNoOrphanHeaderFooterParts(outZip, outDoc, outRels, outCt, "classic-skripsi");

    const plan = await extractDocxPaginationPlan(fixedClassicBlob);
    // Sections:
    // 0: Cover | 1: Kata Pengantar+Daftar Isi | 2: BAB I | 3: BAB II portrait | 4: Landscape diagram | 5: BAB II return portrait | 6: BAB III | 7: Daftar Pustaka | 8: Lampiran A
    assert.equal(plan.sections.length, 9, `Expected 9 OOXML sections, got ${plan.sections.length}: ${JSON.stringify(plan.sections.map((s) => ({ idx: s.index, fmt: s.pgNumFmt, start: s.pgNumStart, titlePg: s.titlePg, orient: s.orientation })))}`);

    // 0: Cover
    assert.equal(plan.sections[0].titlePg, true);
    assert.equal(plan.sections[0].pgNumFmt, "lowerRoman");
    assert.equal(plan.sections[0].pgNumStart, 1);
    assert.equal(plan.sections[0].firstFooter, null);
    assert.equal(plan.sections[0].defaultFooter, null);

    // 1: Front-Matter Roman (no titlePg, default footer center, explicit blank defaultHeader)
    assert.equal(plan.sections[1].titlePg, false);
    assert.equal(plan.sections[1].pgNumFmt, "lowerRoman");
    assert.equal(plan.sections[1].pgNumStart, 2);
    assert.equal(plan.sections[1].defaultFooter?.hasPageField, true);
    assert.equal(plan.sections[1].defaultFooter?.align, "center");
    assert.equal(plan.sections[1].defaultHeader?.hasPageField, false);

    // 2: BAB I (titlePg, decimal start=1, firstFooter center, defaultHeader right, blank firstHeader & defaultFooter)
    assert.equal(plan.sections[2].titlePg, true);
    assert.equal(plan.sections[2].pgNumFmt, "decimal");
    assert.equal(plan.sections[2].pgNumStart, 1);
    assert.equal(plan.sections[2].firstFooter?.hasPageField, true);
    assert.equal(plan.sections[2].firstFooter?.align, "center");
    assert.equal(plan.sections[2].defaultHeader?.hasPageField, true);
    assert.equal(plan.sections[2].defaultHeader?.align, "right");
    assert.equal(plan.sections[2].firstHeader?.hasPageField, false, "Chapter firstHeader must be explicit blank part");
    assert.equal(plan.sections[2].defaultFooter?.hasPageField, false, "Chapter defaultFooter must be explicit blank part");

    // 3: BAB II portrait (titlePg, decimal continuous NO start)
    assert.equal(plan.sections[3].titlePg, true);
    assert.equal(plan.sections[3].pgNumFmt, "decimal");
    assert.equal(plan.sections[3].pgNumStart, null, "BAB II must NOT reset pgNumStart");
    assert.equal(plan.sections[3].firstFooter?.hasPageField, true);
    assert.equal(plan.sections[3].defaultHeader?.hasPageField, true);

    // 4 & 5: Intermediate Landscape & return portrait inside BAB II (NO titlePg, defaultHeader right, blank defaultFooter, continuous)
    assert.equal(plan.sections[4].orientation, "landscape");
    assert.equal(plan.sections[4].titlePg, false, "Intermediate landscape section must NOT have titlePg");
    assert.equal(plan.sections[4].pgNumFmt, "decimal");
    assert.equal(plan.sections[4].pgNumStart, null);
    assert.equal(plan.sections[4].defaultHeader?.hasPageField, true);
    assert.equal(plan.sections[4].defaultFooter?.hasPageField, false);
    assert.equal(plan.sections[5].orientation, "portrait");
    assert.equal(plan.sections[5].titlePg, false, "Continuation portrait inside BAB II must NOT have titlePg");
    assert.equal(plan.sections[5].defaultHeader?.hasPageField, true);

    // 6, 7, 8: BAB III, DAFTAR PUSTAKA, LAMPIRAN A (each titlePg, decimal continuous NO start)
    for (const chSecIdx of [6, 7, 8]) {
      const sec = plan.sections[chSecIdx];
      assert.equal(sec.titlePg, true, `Section ${chSecIdx} must set titlePg`);
      assert.equal(sec.pgNumFmt, "decimal");
      assert.equal(sec.pgNumStart, null, `Section ${chSecIdx} must continue page numbering`);
      assert.equal(sec.firstFooter?.hasPageField, true);
      assert.equal(sec.firstFooter?.align, "center");
      assert.equal(sec.defaultHeader?.hasPageField, true);
      assert.equal(sec.defaultHeader?.align, "right");
      assert.equal(sec.firstHeader?.hasPageField, false);
      assert.equal(sec.defaultFooter?.hasPageField, false);
    }

    // Verify w:dirty="true" on generated PAGE fields in header & footer XMLs
    for (const fname of Object.keys(outZip.files).filter((n) => /^word\/(?:header|footer)\d+\.xml$/i.test(n))) {
      const fXml = await outZip.file(fname).async("text");
      if (/\bPAGE\b/.test(fXml)) {
        assert.ok(fXml.includes('dirty="true"'), `${fname} PAGE field must carry w:dirty="true"`);
      }
    }

    // Verify computePageNumberPlacements produces exact footer/center on page 1 and header/right on continuation pages
    const simPages = [
      { sectionIndex: 0, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // Cover -> none
      { sectionIndex: 1, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // ii footer/center
      { sectionIndex: 1, isContinuationOfPreviousPage: true, hasBodyChapterStart: false },  // iii footer/center
      { sectionIndex: 2, isContinuationOfPreviousPage: false, hasBodyChapterStart: true },  // BAB I p1 -> 1 footer/center
      { sectionIndex: 2, isContinuationOfPreviousPage: true, hasBodyChapterStart: false },  // BAB I p2 -> 2 header/right
      { sectionIndex: 3, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // BAB II p1 -> 3 footer/center
      { sectionIndex: 3, isContinuationOfPreviousPage: true, hasBodyChapterStart: false },  // BAB II p2 -> 4 header/right
      { sectionIndex: 4, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // Landscape -> 5 header/right
      { sectionIndex: 5, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // Return portrait -> 6 header/right
      { sectionIndex: 6, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // BAB III p1 -> 7 footer/center
      { sectionIndex: 6, isContinuationOfPreviousPage: true, hasBodyChapterStart: false },  // BAB III p2 -> 8 header/right
      { sectionIndex: 7, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // Daftar Pustaka -> 9 footer/center
      { sectionIndex: 8, isContinuationOfPreviousPage: false, hasBodyChapterStart: false }, // Lampiran -> 10 footer/center
    ];
    const placements = computePageNumberPlacements(plan, simPages, classicRule);
    assert.deepEqual(
      placements.map((p) => `${p.label || "-"}:${p.placement}/${p.align}`),
      [
        "-:none/center",
        "ii:footer/center",
        "iii:footer/center",
        "1:footer/center",
        "2:header/right",
        "3:footer/center",
        "4:header/right",
        "5:header/right",
        "6:header/right",
        "7:footer/center",
        "8:header/right",
        "9:footer/center",
        "10:footer/center",
      ]
    );

    // Template extractor round-trip must detect chapter-bottom-else-top-right
    const roundTripFile = new File([await fixedClassicBlob.arrayBuffer()], "classic-out.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const extractedClassic = await extractRuleFromTemplate(roundTripFile);
    assert.equal(
      extractedClassic.rule.pageNumbering?.position,
      "chapter-bottom-else-top-right",
      "Template extractor must auto-detect chapter-bottom-else-top-right"
    );

    // 2. Verify AI pageBreakBefore: false NEVER overrides mandatory preset breaks (BAB II, DAFTAR PUSTAKA, LAMPIRAN)
    const overrideZip = new JSZip();
    overrideZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}">
  <w:body>
    <w:p><w:r><w:t>SKRIPSI PENGUJIAN OVERRIDE</w:t></w:r></w:p>
    <w:p><w:r><w:t>Tahun 2026</w:t></w:r></w:p>
    <w:p><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB I PENDAHULUAN ............................................ 1</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Isi bab pertama.</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB II METODE PENELITIAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Isi bab kedua.</w:t></w:r></w:p>
    <w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p>
    <w:p><w:r><w:t>Laudon, K. C. (2018). Management Information Systems. New York: Pearson.</w:t></w:r></w:p>
    <w:p><w:r><w:t>LAMPIRAN A</w:t></w:r></w:p>
    <w:p><w:r><w:t>Data lampiran pengujian.</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
  </w:body>
</w:document>`
    );
    const overrideFile = new File([await overrideZip.generateAsync({ type: "nodebuffer" })], "override-pbb.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const fixedOverrideBlob = await autoFixDocx(overrideFile, baseSkripsi, {
      mode: "ai",
      aiAnalysis: {
        source: "ai",
        documentLanguage: "id",
        detectedProperNouns: [],
        bab1StartIndex: 4,
        paragraphDecisions: [
          { index: 4, role: "heading1", pageBreakBefore: false, alignment: "center", italicTerms: [] },
          { index: 6, role: "heading1", pageBreakBefore: false, alignment: "center", italicTerms: [] },
          { index: 8, role: "heading1", pageBreakBefore: false, alignment: "center", italicTerms: [] },
          { index: 10, role: "heading1", pageBreakBefore: false, alignment: "center", italicTerms: [] },
        ],
        roleSuggestions: [],
        editorialWarnings: [],
      },
    });
    const ovZip = await JSZip.loadAsync(await fixedOverrideBlob.arrayBuffer());
    const ovDoc = parser.parseFromString(
      await ovZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const ovParas = Array.from(ovDoc.getElementsByTagNameNS(W_NS, "p"));
    const findParaByText = (needle) =>
      ovParas.find((p) =>
        Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("").trim().startsWith(needle)
      );

    const ovBab1 = ovParas.find(
      (p) =>
        Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("").trim() === "BAB I PENDAHULUAN" &&
        !Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("").includes("..")
    );
    const ovBab2 = findParaByText("BAB II METODE");
    const ovBib = findParaByText("DAFTAR PUSTAKA");
    const ovLamp = findParaByText("LAMPIRAN A");
    assert.ok(ovBab1 && ovBab2 && ovBib && ovLamp, "All headings must exist in override test output");
    assert.equal(
      directChild(directChild(ovBab1, "pPr"), "pageBreakBefore"),
      null,
      "BAB I immediately after sectPr must NOT get duplicate pageBreakBefore"
    );
    assert.ok(
      directChild(directChild(ovBab2, "pPr"), "pageBreakBefore"),
      "BAB II must NOT let AI pageBreakBefore:false suppress mandatory h1PageBreak"
    );
    assert.ok(
      directChild(directChild(ovBib, "pPr"), "pageBreakBefore"),
      "DAFTAR PUSTAKA must NOT let AI pageBreakBefore:false suppress bibliography.pageBreakBefore"
    );
    assert.ok(
      directChild(directChild(ovLamp, "pPr"), "pageBreakBefore"),
      "LAMPIRAN A must NOT let AI pageBreakBefore:false suppress mandatory h1PageBreak"
    );
  }

  console.log("Test 23: Phase 3 — Caption sequence/position audit, 1-click renumber (sequential & per-chapter), & Word TOC/List fields...");
  {
    const phase3Zip = new JSZip();
    phase3Zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`
    );
    phase3Zip.file(
      "word/_rels/document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`
    );
    phase3Zip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}">
  <w:body>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>SKRIPSI COVER LAYOUT</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>
    <w:p><w:r><w:t>KATA PENGANTAR .................................................... ii</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB I PENDAHULUAN ............................................... 1</w:t></w:r></w:p>
    <w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:fmt="lowerRoman" w:start="2"/></w:sectPr></w:pPr><w:r><w:t>BAB II METODE PENELITIAN .......................................... 4</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR TABEL</w:t></w:r></w:p>
    <w:p><w:r><w:t>Tabel 1. Data Siswa ............................................... 2</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>
    <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Tabel 1.</w:t></w:r><w:r><w:t> Data Siswa </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Testing</w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Isi tabel satu</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Isi tabel salah posisi</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:r><w:t>Tabel 3. Hasil Uji Terlewat Nomor</w:t></w:r></w:p>
    <w:p><w:r><w:t>Tabel 9 menunjukkan penjelasan prosa yang tidak boleh diubah menjadi caption.</w:t></w:r></w:p>
    <w:p><w:r><w:drawing/></w:r></w:p>
    <w:p><w:r><w:t>Gambar 1. Arsitektur Sistem</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB II METODE PENELITIAN</w:t></w:r></w:p>
    <w:p><w:r><w:t>Tabel 4. Evaluasi Tahap Dua</w:t></w:r></w:p>
    <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Isi tabel bab dua</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:p><w:r><w:t>Gambar 3. Diagram Blok Salah Posisi</w:t></w:r></w:p>
    <w:p><w:r><w:drawing/></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:fmt="decimal" w:start="1"/></w:sectPr>
  </w:body>
</w:document>`
    );

    const p3Blob = new Blob([await phase3Zip.generateAsync({ type: "nodebuffer" })], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    // 1. Audit captions
    const capAudit = await auditCaptions(p3Blob);
    assert.equal(capAudit.tables.length, 3, `Expected 3 table captions (skipping TOC & prose), got ${capAudit.tables.length}`);
    assert.equal(capAudit.figures.length, 2, `Expected 2 figure captions, got ${capAudit.figures.length}`);
    assert.equal(capAudit.tables[0].position, "above");
    assert.equal(capAudit.tables[1].position, "below");
    assert.equal(capAudit.figures[0].position, "below");
    assert.equal(capAudit.figures[1].position, "above");

    assert.ok(
      capAudit.sequenceIssues.some((s) => s.kind === "table" && s.type === "skipped" && s.captionText.includes("Tabel 3")),
      "auditCaptions must detect skipped table number (Tabel 1 -> Tabel 3)"
    );
    assert.ok(
      capAudit.sequenceIssues.some((s) => s.kind === "figure" && s.type === "skipped" && s.captionText.includes("Gambar 3")),
      "auditCaptions must detect skipped figure number (Gambar 1 -> Gambar 3)"
    );
    assert.equal(capAudit.positionIssues.length, 2, `Expected 2 position issues, got ${JSON.stringify(capAudit.positionIssues)}`);
    assert.equal(capAudit.positionIssues[0].actualPosition, "below");
    assert.equal(capAudit.positionIssues[0].expectedPosition, "above");
    assert.equal(capAudit.positionIssues[1].actualPosition, "above");
    assert.equal(capAudit.positionIssues[1].expectedPosition, "below");

    // 2. Sequential renumber (1, 2, 3) preserving runs & leaving prose/TOC intact
    const { blob: seqBlob, updatedCount: seqUpdated } = await renumberCaptions(p3Blob, "sequential");
    assert.equal(seqUpdated, 3, "Expected 3 mismatched numbers (Tabel 3->2, Tabel 4->3, Gambar 3->2) to update");
    const seqAudit = await auditCaptions(seqBlob);
    assert.equal(seqAudit.sequenceIssues.length, 0, `Sequential renumber must resolve all sequenceIssues: ${JSON.stringify(seqAudit.sequenceIssues)}`);
    assert.deepEqual(seqAudit.tables.map((t) => t.number), ["1", "2", "3"]);
    assert.deepEqual(seqAudit.figures.map((f) => f.number), ["1", "2"]);

    const seqZip = await JSZip.loadAsync(await seqBlob.arrayBuffer());
    const seqDoc = parser.parseFromString(
      await seqZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const seqParas = Array.from(seqDoc.getElementsByTagNameNS(W_NS, "p")).map((p) =>
      Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("")
    );
    assert.ok(seqParas.some((t) => t.startsWith("Tabel 9 menunjukkan")), "Prose 'Tabel 9 menunjukkan...' must stay untouched");
    assert.ok(seqParas.some((t) => t.includes("Tabel 1. Data Siswa ............................................... 2")), "DAFTAR TABEL static line must stay untouched during renumberCaptions");

    // Verify bold/italic run formatting survived on Tabel 1
    const firstTableCapP = Array.from(seqDoc.getElementsByTagNameNS(W_NS, "p")).find((p) =>
      Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("").includes("Data Siswa Testing")
    );
    const firstCapRuns = Array.from(firstTableCapP.getElementsByTagNameNS(W_NS, "r"));
    assert.ok(directChild(directChild(firstCapRuns[0], "rPr"), "b"), "Bold formatting on 'Tabel 1.' must be preserved");
    assert.ok(directChild(directChild(firstCapRuns[2], "rPr"), "i"), "Italic formatting on 'Testing' must be preserved");

    // 3. Per-chapter renumber (1.1, 1.2, 2.1) + pre-chapter fallback
    const { blob: chapBlob, updatedCount: chapUpdated } = await renumberCaptions(seqBlob, "per-chapter");
    assert.equal(chapUpdated, 5, "All 5 captions should switch to chapter-scoped numbers");
    const chapAudit = await auditCaptions(chapBlob);
    assert.equal(chapAudit.sequenceIssues.length, 0, `Per-chapter renumber must produce valid chapter sequence: ${JSON.stringify(chapAudit.sequenceIssues)}`);
    assert.deepEqual(chapAudit.tables.map((t) => t.number), ["1.1", "1.2", "2.1"]);
    assert.deepEqual(chapAudit.figures.map((f) => f.number), ["1.1", "2.1"]);

    // 4. Static Word Lists -> Native TOC fields + sectPr & settings.xml preservation
    const beforeLists = await detectStaticWordLists(chapBlob);
    assert.deepEqual(beforeLists.staticSections, ["DAFTAR ISI", "DAFTAR TABEL"]);
    assert.deepEqual(beforeLists.fieldSections, []);

    const { blob: tocFieldBlob, convertedSections } = await convertStaticListsToWordFields(chapBlob);
    assert.deepEqual(convertedSections, ["DAFTAR ISI", "DAFTAR TABEL"]);

    const tocZip = await JSZip.loadAsync(await tocFieldBlob.arrayBuffer());
    const tocDoc = parser.parseFromString(
      await tocZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const tocInstrs = Array.from(tocDoc.getElementsByTagNameNS(W_NS, "instrText")).map(
      (n) => n.textContent ?? ""
    );
    assert.ok(tocInstrs.some((s) => s.includes('TOC \\o "1-3" \\h \\z \\u')), "Expected native Word TOC instruction for DAFTAR ISI");
    assert.ok(tocInstrs.some((s) => s.includes('TOC \\h \\z \\c "Tabel"')), "Expected native Word List of Tables instruction for DAFTAR TABEL");

    const dirtyBegins = Array.from(tocDoc.getElementsByTagNameNS(W_NS, "fldChar")).filter(
      (fc) => attrW(fc, "fldCharType") === "begin" && attrW(fc, "dirty") === "true"
    );
    assert.equal(dirtyBegins.length, 2, "Both converted TOC fields must carry w:dirty='true'");
    assert.equal(
      Array.from(tocDoc.getElementsByTagNameNS(W_NS, "fldChar")).filter((fc) => attrW(fc, "fldCharType") === "end").length,
      2,
      "Both converted TOC fields must close cleanly with fldChar end"
    );

    const tocSectPrs = Array.from(tocDoc.getElementsByTagNameNS(W_NS, "sectPr"));
    assert.equal(tocSectPrs.length, 2, "Preserved front-matter sectPr + final body sectPr");
    assert.equal(attrW(directChild(tocSectPrs[0], "pgNumType"), "fmt"), "lowerRoman");
    assert.equal(attrW(directChild(tocSectPrs[0], "pgNumType"), "start"), "2");

    const settingsXml = await tocZip.file("word/settings.xml")?.async("text");
    assert.ok(settingsXml && settingsXml.includes("updateFields") && settingsXml.includes('val="true"'), "word/settings.xml must enable <w:updateFields w:val=\"true\"/>");

    // Idempotency after field conversion
    const afterLists = await detectStaticWordLists(tocFieldBlob);
    assert.deepEqual(afterLists.staticSections, []);
    assert.deepEqual(afterLists.fieldSections, ["DAFTAR ISI", "DAFTAR TABEL"]);
    const secondConvert = await convertStaticListsToWordFields(tocFieldBlob);
    assert.deepEqual(secondConvert.convertedSections, [], "Already-converted TOC fields must not be double-wrapped");
  }

  console.log("Test 24: Phase 4 — Standards-aware TOC self-heading, presetSharing token & JSON export/import validation...");
  {
    const kampusPreset = FORMAT_PRESETS.find((p) => p.id === "skripsi-4433");
    const apaPreset = FORMAT_PRESETS.find((p) => p.id === "apa-standar");
    assert.equal(kampusPreset?.toc?.includeSelfHeading, true, "Kampus preset must includeSelfHeading=true");
    assert.equal(apaPreset?.toc?.includeSelfHeading, false, "APA preset must includeSelfHeading=false");

    // 1. Share token round-trip & invalid token rejection
    const sharedSourceRule = {
      ...kampusPreset,
      name: "Skripsi Teknik Informatika FT-UNM (Klasik)",
      marginsCm: { top: 4, left: 4, right: 3, bottom: 3 },
      fontFamily: "Times New Roman",
      pageNumbering: {
        ...kampusPreset.pageNumbering,
        mode: "kampus",
        position: "chapter-bottom-else-top-right",
      },
      toc: { includeSelfHeading: false },
    };
    const token = encodePresetToShareToken(sharedSourceRule);
    assert.ok(token.length > 20 && token.length <= 4096 && /^[A-Za-z0-9_-]+$/.test(token));
    const shareUrl = buildPresetShareUrl(sharedSourceRule, "https://rapilaporan.local", "/");
    assert.equal(shareUrl, `https://rapilaporan.local/?preset=${token}`);

    const decoded = decodePresetFromShareToken(token);
    assert.ok(decoded, "Valid token must decode cleanly");
    assert.equal(decoded.name, sharedSourceRule.name);
    assert.deepEqual(decoded.marginsCm, sharedSourceRule.marginsCm);
    assert.equal(decoded.fontFamily, "Times New Roman");
    assert.equal(decoded.pageNumbering?.position, "chapter-bottom-else-top-right");
    assert.equal(decoded.toc?.includeSelfHeading, false);

    assert.equal(decodePresetFromShareToken("not-a-valid-token!!!"), null);
    assert.equal(decodePresetFromShareToken(""), null);
    const badMarginToken = Buffer.from(
      JSON.stringify({
        v: 1,
        r: { ...sharedSourceRule, marginsCm: { top: 25, left: 4, right: 3, bottom: 3 } },
      }),
      "utf8"
    )
      .toString("base64url");
    assert.equal(decodePresetFromShareToken(badMarginToken), null, "Token with out-of-range margin must return null");

    // 2. JSON export / import (bundle, single object, and invalid/out-of-range rejection)
    const exportedJson = exportPresetsToJson([sharedSourceRule, apaPreset]);
    const reimportedBundle = parseImportedPresetsJson(exportedJson);
    assert.equal(reimportedBundle.length, 2, "Bundle export/import must round-trip 2 valid presets");
    assert.equal(reimportedBundle[0].pageNumbering?.position, "chapter-bottom-else-top-right");
    assert.equal(reimportedBundle[1].toc?.includeSelfHeading, false);

    const singleImported = parseImportedPresetsJson(JSON.stringify(sharedSourceRule));
    assert.equal(singleImported.length, 1, "Single FormatRule JSON object must import cleanly");

    // Exhaustive round-trip over ALL 14 FORMAT_PRESETS + custom classic zero-space/zero-indent + BOM + wrapper variants
    const classicZeroRule = {
      ...kampusPreset,
      name: "Skripsi Klasik Zero Space Indent",
      spaceAfterPt: 0,
      firstLineIndentCm: 0,
      pageNumbering: {
        ...kampusPreset.pageNumbering,
        mode: "kampus",
        position: "chapter-bottom-else-top-right",
      },
      toc: { includeSelfHeading: true },
    };
    delete classicZeroRule.id;
    delete classicZeroRule.description;
    for (const presetItem of [...FORMAT_PRESETS, classicZeroRule]) {
      const jsonOut = exportPresetsToJson([presetItem]);
      const parsedBack = parseImportedPresetsJson(`\uFEFF${jsonOut}`);
      assert.equal(parsedBack.length, 1, `Export/Import round-trip must succeed for preset '${presetItem.name}'`);
      assert.equal(parsedBack[0].name, presetItem.name);
      assert.equal(parsedBack[0].spaceAfterPt, presetItem.spaceAfterPt);
      assert.equal(parsedBack[0].firstLineIndentCm, presetItem.firstLineIndentCm);
      assert.equal(parsedBack[0].pageNumbering?.position, presetItem.pageNumbering?.position);
    }
    assert.equal(parseImportedPresetsJson(JSON.stringify({ preset: classicZeroRule })).length, 1, "{ preset } wrapper must import cleanly");
    assert.equal(parseImportedPresetsJson(JSON.stringify({ rule: classicZeroRule })).length, 1, "{ rule } wrapper must import cleanly");

    assert.deepEqual(parseImportedPresetsJson("{not valid json"), [], "Malformed JSON must be rejected cleanly");
    assert.equal(sanitizeImportedFormatRule({ foo: "bar" }), null);
    const partialRejectBundle = parseImportedPresetsJson(
      JSON.stringify([
        sharedSourceRule,
        { ...sharedSourceRule, name: "Invalid Negative Margin", marginsCm: { top: -1, left: 4, right: 3, bottom: 3 } },
        { ...sharedSourceRule, name: "Invalid Huge Margin", marginsCm: { top: 4, left: 19, right: 3, bottom: 3 } },
      ])
    );
    assert.equal(partialRejectBundle.length, 1, "Out-of-range margin presets must be rejected during JSON import");

    // 3. Standards-aware TOC self-heading preservation/removal during convertStaticListsToWordFields
    const makeTocDoc = async () => {
      const z = new JSZip();
      z.file(
        "[Content_Types].xml",
        `<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`
      );
      z.file(
        "word/styles.xml",
        `<?xml version="1.0" encoding="UTF-8"?>
<w:styles xmlns:w="${W_NS}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>
</w:styles>`
      );
      z.file(
        "word/document.xml",
        `<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="${W_NS}">
  <w:body>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>
    <w:p><w:r><w:t>BAB I PENDAHULUAN ............................................... 1</w:t></w:r></w:p>
    <w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:fmt="lowerRoman" w:start="2"/></w:sectPr></w:pPr><w:r><w:t>DAFTAR TABEL ..................................................... iii</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>DAFTAR TABEL</w:t></w:r></w:p>
    <w:p><w:r><w:t>Tabel 1. Ringkasan .................................................. 2</w:t></w:r></w:p>
    <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgNumType w:fmt="decimal" w:start="1"/></w:sectPr>
  </w:body>
</w:document>`
      );
      return new Blob([await z.generateAsync({ type: "nodebuffer" })], {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
    };

    const srcBlob = await makeTocDoc();

    // Kampus: keeps Heading1 + outlineLvl="0" on DAFTAR ISI
    const { blob: kampusTocBlob } = await convertStaticListsToWordFields(srcBlob, { rule: kampusPreset });
    const kZip = await JSZip.loadAsync(await kampusTocBlob.arrayBuffer());
    const kDoc = parser.parseFromString(await kZip.file("word/document.xml").async("text"), "application/xml");
    const kDaftarIsi = Array.from(kDoc.getElementsByTagNameNS(W_NS, "p")).find(
      (p) => Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("").trim() === "DAFTAR ISI"
    );
    const kPPr = directChild(kDaftarIsi, "pPr");
    assert.equal(attrW(directChild(kPPr, "pStyle"), "val"), "Heading1", "Kampus DAFTAR ISI must keep Heading1");
    assert.equal(attrW(directChild(kPPr, "outlineLvl"), "val"), "0", "Kampus DAFTAR ISI must keep outlineLvl='0'");

    // APA/International: clears Heading1 + outlineLvl on DAFTAR ISI while preserving visual H1 formatting & DAFTAR TABEL Heading1
    const { blob: apaTocBlob } = await convertStaticListsToWordFields(srcBlob, { rule: apaPreset });
    const aZip = await JSZip.loadAsync(await apaTocBlob.arrayBuffer());
    const aDoc = parser.parseFromString(await aZip.file("word/document.xml").async("text"), "application/xml");
    const aParas = Array.from(aDoc.getElementsByTagNameNS(W_NS, "p"));
    const aDaftarIsi = aParas.find(
      (p) => Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("").trim() === "DAFTAR ISI"
    );
    const aDaftarIsiPPr = directChild(aDaftarIsi, "pPr");
    assert.equal(directChild(aDaftarIsiPPr, "pStyle"), null, "APA TOC heading must clear Heading1 so it does not self-list");
    assert.equal(directChild(aDaftarIsiPPr, "outlineLvl"), null, "APA TOC heading must clear outlineLvl");
    const aFirstRunRPr = directChild(directChild(aDaftarIsi, "r"), "rPr");
    assert.ok(directChild(aFirstRunRPr, "b"), "APA TOC heading must preserve explicit bold formatting");
    assert.ok(Number(attrW(directChild(aFirstRunRPr, "sz"), "val") ?? 0) >= 24, "APA TOC heading must preserve explicit H1 font size");

    const aDaftarTabel = aParas.find(
      (p) => Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent ?? "").join("").trim() === "DAFTAR TABEL"
    );
    const aDaftarTabelPPr = directChild(aDaftarTabel, "pPr");
    assert.equal(attrW(directChild(aDaftarTabelPPr, "pStyle"), "val"), "Heading1", "DAFTAR TABEL must retain Heading1 so it stays listed in TOC");
    assert.equal(attrW(directChild(aDaftarTabelPPr, "outlineLvl"), "val"), "0", "DAFTAR TABEL must retain outlineLvl='0'");

    const aInstrs = Array.from(aDoc.getElementsByTagNameNS(W_NS, "instrText")).map((n) => n.textContent ?? "");
    assert.ok(aInstrs.some((s) => s.includes('TOC \\o "1-3" \\h \\z \\u')));
    const aSectPrs = Array.from(aDoc.getElementsByTagNameNS(W_NS, "sectPr"));
    assert.equal(aSectPrs.length, 2, "Preserved front-matter sectPr on TOC field");
  }

  console.log("Test 25: KBBI safelist expansion, 2-letter block & 10/10 AI + fresh re-audit foreign-italic consistency...");
  {
    for (const kbbiWord of [
      "Prototipe",
      "autentikasi",
      "otorisasi",
      "antarmuka",
      "kardinalitas",
      "peladen",
      "pemasok",
      "diagram",
      "diagram konteks",
    ]) {
      assert.equal(
        isValidAiItalicCandidate(kbbiWord),
        false,
        `KBBI word '${kbbiWord}' must never be accepted as AI italic candidate`
      );
    }
    for (const shortToken of ["id", "ui", "ux", "no", "di", "ke"]) {
      assert.equal(
        isValidAiItalicCandidate(shortToken),
        false,
        `2-letter token '${shortToken}' must be rejected as bare AI italic candidate`
      );
    }
    for (const allowed of ["et al.", "in vitro", "use case", "real-time", "usability"]) {
      assert.equal(
        isValidAiItalicCandidate(allowed),
        true,
        `Valid foreign/Latin term '${allowed}' should remain accepted`
      );
    }

    // Direct findForeignSpans(aiAuthoritative: true) callers retain strict AI-only behavior
    assert.deepEqual(
      findForeignSpans("Pengujian workflow dan database terpisah.", {
        aiAuthoritative: true,
        aiItalicTerms: [],
      }),
      [],
      "Direct findForeignSpans({ aiAuthoritative: true }) without supplementCuratedTerms must remain unchanged"
    );

    const skripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    assert.ok(skripsiRule, "skripsi-4433 preset must exist");

    const z = new JSZip();
    z.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    z.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    z.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
    );
    z.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>ANALISIS SISTEM INFORMASI KAMPUS</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>SKRIPSI</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>BAB I PENDAHULUAN ................................................ 1</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1.1 Latar Belakang</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Prototipe sistem autentikasi dibangun untuk mengelola id pengguna dan data transaksi secara aman pada jaringan komputer kampus dalam penelitian ini.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Pengembangan sistem menerapkan skenario use case, website layanan, database terpusat, optimasi query, evaluasi usability, dan pemantauan real-time oleh tim pengembang.</w:t></w:r></w:p>` +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="2268" w:left="2268"/></w:sectPr>` +
        `</w:body></w:document>`
    );

    const inBuf = await z.generateAsync({ type: "nodebuffer" });
    const inFile = new File([inBuf], "skripsi-kbbi.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    const mockAi = {
      source: "ai",
      model: "gemini-3.5-flash-lite",
      documentLanguage: "id",
      detectedProperNouns: [],
      bab1StartIndex: 4,
      paragraphDecisions: [
        {
          index: 6,
          role: "body",
          italicTerms: ["Prototipe", "autentikasi", "id"],
        },
        {
          index: 7,
          role: "body",
          italicTerms: [], // Simulate AI omitting common foreign terms
        },
      ],
      roleSuggestions: [],
      editorialWarnings: [],
    };

    const auditBefore = await auditDocx(inFile, skripsiRule, { mode: "ai", aiAnalysis: mockAi });
    assert.ok(
      auditBefore.issues.some((i) => i.id === "foreign-italic"),
      "Audit before auto-fix must catch omitted unitalicized foreign terms"
    );
    assert.ok(auditBefore.score < 100, `Expected score < 100 before fix, got ${auditBefore.score}`);

    const fixedBlob = await autoFixDocx(inFile, skripsiRule, {
      mode: "ai",
      aiAnalysis: mockAi,
      italicizeForeignTerms: true,
    });
    const fixedBuf = Buffer.from(await fixedBlob.arrayBuffer());
    const fixedFile = new File([fixedBuf], "skripsi-kbbi_rapi.docx", {
      type: fixedBlob.type,
    });

    const fixedZip = await JSZip.loadAsync(fixedBuf);
    const fixedDoc = parser.parseFromString(
      await fixedZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const fixedPs = directChildren(fixedDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
    const getParaTextLocal = (p) =>
      Array.from(p.getElementsByTagNameNS(W_NS, "t"))
        .map((n) => n.textContent ?? "")
        .join("");
    const collectItalicLocal = (p) =>
      directChildren(p, "r").map((r) => {
        const rPr = directChild(r, "rPr");
        const iEl = directChild(rPr, "i");
        const val = iEl ? attrW(iEl, "val") : null;
        return {
          text: Array.from(r.getElementsByTagNameNS(W_NS, "t"))
            .map((t) => t.textContent ?? "")
            .join(""),
          italic: Boolean(iEl && val !== "0" && val !== "false"),
        };
      });

    const paraPrototipe = fixedPs.find((p) => getParaTextLocal(p).includes("Prototipe sistem autentikasi"));
    assert.ok(paraPrototipe, "Expected paragraph with Prototipe & autentikasi");
    const protoItalics = collectItalicLocal(paraPrototipe).filter((r) => r.italic);
    assert.equal(
      protoItalics.length,
      0,
      `Prototipe, autentikasi, and id must stay plain upright, got ${JSON.stringify(protoItalics)}`
    );

    const paraTerms = fixedPs.find((p) => getParaTextLocal(p).includes("use case"));
    assert.ok(paraTerms, "Expected paragraph with curated foreign terms");
    const termRuns = collectItalicLocal(paraTerms);
    for (const expectedTerm of ["use case", "website", "database", "query", "usability", "real-time"]) {
      assert.ok(
        termRuns.some(
          (r) => r.italic && r.text.toLowerCase().includes(expectedTerm.toLowerCase())
        ),
        `Foreign term '${expectedTerm}' must be italicized cleanly, got ${JSON.stringify(termRuns)}`
      );
    }

    const auditAfterWithAi = await auditDocx(fixedFile, skripsiRule, {
      mode: "ai",
      aiAnalysis: mockAi,
    });
    assert.equal(
      auditAfterWithAi.issues.some((i) => i.id === "foreign-italic"),
      false,
      `After-audit with AI context must clear foreign-italic, got ${JSON.stringify(auditAfterWithAi.issues)}`
    );
    assert.equal(
      auditAfterWithAi.score,
      100,
      `After-audit with AI context must reach 100%, got ${auditAfterWithAi.score} (${JSON.stringify(auditAfterWithAi.issues)})`
    );
    assert.equal(
      auditAfterWithAi.passedChecks,
      auditAfterWithAi.totalChecks,
      `After-audit must pass all checks (${auditAfterWithAi.passedChecks}/${auditAfterWithAi.totalChecks})`
    );

    const freshAuditNoAi = await auditDocx(fixedFile, skripsiRule);
    assert.equal(
      freshAuditNoAi.issues.some((i) => i.id === "foreign-italic"),
      false,
      `Fresh re-upload audit without aiAnalysis must clear foreign-italic, got ${JSON.stringify(freshAuditNoAi.issues)}`
    );
    assert.equal(
      freshAuditNoAi.score,
      100,
      `Fresh re-upload audit must reach 100%, got ${freshAuditNoAi.score} (${JSON.stringify(freshAuditNoAi.issues)})`
    );
    assert.equal(
      freshAuditNoAi.passedChecks,
      freshAuditNoAi.totalChecks,
      `Fresh re-upload must pass all checks (${freshAuditNoAi.passedChecks}/${freshAuditNoAi.totalChecks})`
    );
  }

  console.log("Test 26: AI Pass 2 sparse output, 38-para/11k sliding context window, rate-limit headroom & hard blueprint verifier...");
  {
    const skripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    assert.ok(skripsiRule, "skripsi-4433 preset must exist");

    // 1. Sliding context window unit verification: max 38 paras / 11k chars, max 2 before/after <= 200 chars, zero overlap
    assert.equal(MAX_PASS2_CONTEXT_WINDOW, 2);
    assert.equal(MAX_PASS2_CONTEXT_CHARS, 200);
    const syntheticAll = Array.from({ length: 85 }, (_, idx) => ({
      index: idx,
      text: `${"A".repeat(260)} paragraf ke-${idx}`,
      localRole: idx === 0 || idx === 40 ? "h1" : "body",
    }));
    const targetSubset = syntheticAll.filter((p) => p.index !== 0 && p.index !== 40 && p.index !== 84);
    const windowed = buildPass2BatchesWithContext(targetSubset, syntheticAll, 38, 11_000);
    assert.ok(windowed.length >= 3, `Expected >= 3 recall-safe batches, got ${windowed.length}`);
    for (const batch of windowed) {
      assert.ok(batch.paragraphs.length <= 38, `Batch exceeded 38 paragraphs: ${batch.paragraphs.length}`);
      const charSum = batch.paragraphs.reduce((acc, p) => acc + p.text.length, 0);
      assert.ok(charSum <= 11_000, `Batch exceeded 11,000 chars: ${charSum}`);
      assert.ok(batch.contextBefore.length <= 2, `contextBefore exceeded 2: ${batch.contextBefore.length}`);
      assert.ok(batch.contextAfter.length <= 2, `contextAfter exceeded 2: ${batch.contextAfter.length}`);
      const targetSet = new Set(batch.paragraphs.map((p) => p.index));
      const minT = Math.min(...batch.paragraphs.map((p) => p.index));
      const maxT = Math.max(...batch.paragraphs.map((p) => p.index));
      for (const ctx of batch.contextBefore) {
        assert.equal(targetSet.has(ctx.index), false, "contextBefore must never overlap batch target indices");
        assert.ok(ctx.index < minT, "contextBefore index must strictly precede batch target");
        assert.ok(ctx.text.length <= 200, `contextBefore text must cap at 200 chars, got ${ctx.text.length}`);
      }
      for (const ctx of batch.contextAfter) {
        assert.equal(targetSet.has(ctx.index), false, "contextAfter must never overlap batch target indices");
        assert.ok(ctx.index > maxT, "contextAfter index must strictly follow batch target");
        assert.ok(ctx.text.length <= 200, `contextAfter text must cap at 200 chars, got ${ctx.text.length}`);
      }
    }
    const cleanCtx = sanitizeContextParagraphs(
      [{ index: 5, text: "overlap" }, { index: 2, text: "B".repeat(250), localRole: "caption" }, { index: 1, text: "before" }, { index: 0, text: "excess" }],
      new Set([5]),
      2,
      200
    );
    assert.equal(cleanCtx.length, 2);
    assert.equal(cleanCtx.some((c) => c.index === 5), false, "sanitizeContextParagraphs must strip target indices");
    assert.equal(cleanCtx[0].text.length, 200, "sanitizeContextParagraphs must truncate to 200 chars");

    // 2. End-to-end Pass 2 sparse output ([] allowed on clean batch!), context-only index stripping & contextual typo fixes
    const sparseZip = new JSZip();
    sparseZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    sparseZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    sparseZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    const sParts = [
      `<w:p><w:r><w:t>SKRIPSI ANALISIS</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`,
    ];
    for (let i = 0; i < 42; i++) {
      const txt =
        i === 40
          ? "Sistem melakukan pencatatan ncatatan transaksi menggunakan proses ses 4.0 secara rutin."
          : `Paragraf bersih ke-${i + 1} menjelaskan analisis sistem informasi akademik terstruktur dengan baik.`;
      sParts.push(`<w:p><w:r><w:t>${txt}</w:t></w:r></w:p>`);
    }
    sparseZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${sParts.join("")}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`
    );
    const sparseFile = new File([await sparseZip.generateAsync({ type: "nodebuffer" })], "sparse-window.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const sparseBlocks = await classifyDocxBlocksForAnalysis(sparseFile, skripsiRule);

    const prevFetchSparse = globalThis.fetch;
    process.env.GEMINI_API_KEY = "dummy-test-key";
    delete process.env.GEMINI_MODEL;
    const seenPass2Batches = [];
    try {
      globalThis.fetch = async (url, init) => {
        const urlStr = String(url);
        if (urlStr === "/api/ai-analyze") {
          return aiAnalyzePost(
            new Request("http://localhost/api/ai-analyze", {
              method: "POST",
              headers: { "Content-Type": "application/json", "x-forwarded-for": "10.0.9.99" },
              body: init?.body,
            })
          );
        }
        const upstreamReq = JSON.parse(String(init?.body ?? "{}"));
        const userJson = JSON.parse(upstreamReq.contents[0].parts[0].text);
        if (Array.isArray(userJson.outline)) {
          return new Response(
            JSON.stringify({
              candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", coverRange: [0, 0], frontMatterRange: null, tocRange: null, bab1StartIndex: 1, bibliographyHeadingIndex: null, appendixHeadingIndex: null, chapterIndices: [1], detectedProperNouns: [] }) }] } }],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        }

        seenPass2Batches.push({
          count: userJson.paragraphs.length,
          before: userJson.contextBefore ?? [],
          after: userJson.contextAfter ?? [],
        });

        const isCleanFirstBatch = userJson.paragraphs.some((p) => p.index === 1);
        const strayContextIdx =
          (userJson.contextBefore && userJson.contextBefore[0]?.index) ??
          (userJson.contextAfter && userJson.contextAfter[0]?.index) ??
          null;

        const decisions = isCleanFirstBatch
          ? [
              // Clean batch returns [] except an intentional stray contextAfter index that MUST be dropped!
              ...(strayContextIdx !== null
                ? [{ index: strayContextIdx, role: "heading2", italicTerms: ["sistem"] }]
                : []),
            ]
          : [
              {
                index: 42, // i=40 (0=cover,1=BAB I,2..=body => 2+40=42)
                textPatches: [
                  { find: "pencatatan ncatatan", replace: "pencatatan", reason: "Hapus suku kata ganda" },
                  { find: "proses ses 4.0", replace: "proses 4.0", reason: "Perbaiki fragmen kata ganda" },
                ],
              },
            ];

        return new Response(
          JSON.stringify({
            candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], bab1StartIndex: 1, paragraphDecisions: decisions, editorialWarnings: [] }) }] } }],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const sparseAiRes = await analyzeDocumentWithAi(sparseFile, sparseBlocks, undefined, skripsiRule);
      assert.equal(sparseAiRes.source, "ai");
      assert.equal(sparseAiRes.batchesTotal, 2, `44 paras with 38/batch must yield 2 batches, got ${sparseAiRes.batchesTotal}`);
      assert.equal(sparseAiRes.batchesCompleted, 2);
      assert.equal(seenPass2Batches.length, 2, "Empty [] batch 1 must NOT trigger any retry");
      assert.equal(seenPass2Batches[0].count, 38);
      assert.equal(seenPass2Batches[0].after.length, 2, "Batch 1 must receive 2 contextAfter items");
      assert.equal(seenPass2Batches[1].before.length, 2, "Batch 2 must receive 2 contextBefore items");
      assert.equal(
        sparseAiRes.paragraphDecisions.some((d) => d.index !== 42),
        false,
        `Stray context-index decision & empty batch must leave only idx 42; got ${JSON.stringify(sparseAiRes.paragraphDecisions)}`
      );

      const sparseFixedBlob = await autoFixDocx(sparseFile, skripsiRule, {
        mode: "ai",
        aiAnalysis: sparseAiRes,
      });
      const sparseFixedDoc = parser.parseFromString(
        await (await JSZip.loadAsync(await sparseFixedBlob.arrayBuffer())).file("word/document.xml").async("text"),
        "application/xml"
      );
      const sparseFixedText = Array.from(sparseFixedDoc.getElementsByTagNameNS(W_NS, "t"))
        .map((n) => n.textContent ?? "")
        .join(" ");
      assert.ok(
        sparseFixedText.includes("melakukan pencatatan transaksi") &&
          sparseFixedText.includes("proses 4.0"),
        `Sparse typo patches must apply cleanly while clean omitted paras stay intact; got snippet=${sparseFixedText.slice(-180)}`
      );
    } finally {
      globalThis.fetch = prevFetchSparse;
      delete process.env.GEMINI_API_KEY;
    }

    // 3. Direct rate-limit IP loop: 25+ sequential Pass 2 batches (+ Pass 1) never hit 429 on single IP
    const rlMap = new Map();
    const rlNow = 5_000_000;
    for (let i = 0; i < 60; i++) {
      assert.equal(
        recordRateLimitAttempt(rlMap, "203.0.113.10", rlNow + i * 200, 60_000, 120, 2_000).allowed,
        true,
        `Batch call #${i + 1} for large 100-page document must be allowed under 120/min window`
      );
    }

    // 4. Direct verifyAndConstrainAiBlueprint invariant checks (code/equation/toc-entry immutability, mandatory pageBreakBefore, >25% rewrite blocking & high-confidence typo pass, KBBI + 2-letter strip)
    assert.equal(hasHighConfidenceTypoEvidence("pencatatan ncatatan", "pencatatan"), true);
    assert.equal(hasHighConfidenceTypoEvidence("proses ses 4.0", "proses 4.0"), true);
    assert.equal(hasHighConfidenceTypoEvidence("melakukan analisis sistem lama", "mengubah aplikasi baru"), false);
    assert.equal(isSafeTextPatch("Smith (2020)", "Smit (2021)", "Menurut Smith (2020), hasil valid."), false);
    assert.equal(isSafeTextPatch("1:N", "1:M", "Kardinalitas relasi 1:N pada tabel."), false);
    assert.equal(isSafeTextPatch("SELECT * FROM users", "SELECT id FROM users", "SELECT * FROM users WHERE id = 1;"), false);
    assert.equal(isSafeTextPatch("2024", "2025", "Data tahun 2024 telah direkap."), false);

    const invDoc = parser.parseFromString(
      `<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="${W_NS}"><w:body>` +
        `<w:p><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>SELECT framework_id FROM users WHERE id = 1;</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>E = m * c^2</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t xml:space="preserve">BAB I PENDAHULUAN\t1</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>BAB II TINJAUAN PUSTAKA</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Prototipe sistem autentikasi id menurut Smith (2020) memakai pencatatan ncatatan pada website tahun 2024 dengan diagram.</w:t></w:r></w:p>` +
        `<w:p><w:r><w:t>Analisis sistem menggunakan pendekatan kualitatif dalam mengolah semua data pengguna.</w:t></w:r></w:p>` +
        `</w:body></w:document>`,
      "application/xml"
    );
    const invPs = directChildren(invDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
    const invBlocks = [
      { index: 0, el: invPs[0], role: "h1", sectionIndex: 0, text: "BAB I PENDAHULUAN", tabText: "BAB I PENDAHULUAN", pStyleVal: "Heading1", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
      { index: 1, el: invPs[1], role: "code", sectionIndex: 0, text: "SELECT framework_id FROM users WHERE id = 1;", tabText: "SELECT framework_id FROM users WHERE id = 1;", pStyleVal: "", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
      { index: 2, el: invPs[2], role: "equation", sectionIndex: 0, text: "E = m * c^2", tabText: "E = m * c^2", pStyleVal: "", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
      { index: 3, el: invPs[3], role: "toc-entry", sectionIndex: 0, text: "BAB I PENDAHULUAN\t1", tabText: "BAB I PENDAHULUAN\t1", pStyleVal: "TOC1", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
      { index: 4, el: invPs[4], role: "h1", sectionIndex: 0, text: "BAB II TINJAUAN PUSTAKA", tabText: "BAB II TINJAUAN PUSTAKA", pStyleVal: "Heading1", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
      { index: 5, el: invPs[5], role: "body", sectionIndex: 0, text: "Prototipe sistem autentikasi id menurut Smith (2020) memakai pencatatan ncatatan pada website tahun 2024 dengan diagram.", tabText: "Prototipe sistem autentikasi id menurut Smith (2020) memakai pencatatan ncatatan pada website tahun 2024 dengan diagram.", pStyleVal: "", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
      { index: 6, el: invPs[6], role: "body", sectionIndex: 0, text: "Analisis sistem menggunakan pendekatan kualitatif dalam mengolah semua data pengguna.", tabText: "Analisis sistem menggunakan pendekatan kualitatif dalam mengolah semua data pengguna.", pStyleVal: "", hasSoftBreak: false, hasPageBreak: false, precededBySectionBreak: false },
    ];
    const invIdxMap = new WeakMap();
    invPs.forEach((pEl, i) => invIdxMap.set(pEl, [i]));
    const invSpecialMap = new WeakMap();
    invSpecialMap.set(invPs[1], "body");
    invSpecialMap.set(invPs[2], "body");
    invSpecialMap.set(invPs[3], "body");
    const invDecMap = new WeakMap();
    invDecMap.set(invPs[1], {
      index: 1,
      role: "body",
      textPatches: [{ find: "users", replace: "pengguna" }],
      italicTerms: ["SELECT"],
    });
    invDecMap.set(invPs[2], {
      index: 2,
      role: "body",
      textPatches: [{ find: "c^2", replace: "c^3" }],
      italicTerms: ["c"],
    });
    invDecMap.set(invPs[3], {
      index: 3,
      role: "body",
      italicTerms: ["Pendahuluan"],
    });
    invDecMap.set(invPs[4], {
      index: 4,
      role: "heading1",
      pageBreakBefore: false,
      italicTerms: [],
    });
    invDecMap.set(invPs[5], {
      index: 5,
      role: "body",
      italicTerms: ["prototipe", "autentikasi", "diagram", "id", "ui", "website"],
      textPatches: [
        { find: "Smith (2020)", replace: "Smit (2021)" },
        { find: "2024", replace: "2025" },
        { find: "pencatatan ncatatan", replace: "pencatatan" },
      ],
    });
    invDecMap.set(invPs[6], {
      index: 6,
      role: "body",
      italicTerms: [],
      textPatches: [
        { find: "pendekatan kualitatif dalam mengolah semua data", replace: "metode baru" },
      ],
    });

    verifyAndConstrainAiBlueprint(
      invBlocks,
      invIdxMap,
      {
        documentLanguage: "id",
        detectedProperNouns: [],
        bab1StartIndex: 0,
        paragraphDecisions: [],
        roleSuggestions: [],
        source: "ai",
      },
      skripsiRule,
      invSpecialMap,
      invDecMap
    );

    assert.equal(invBlocks[1].role, "code", "Code block role must remain immutable");
    assert.equal(invBlocks[2].role, "equation", "Equation block role must remain immutable");
    assert.equal(invBlocks[3].role, "toc-entry", "TOC entry role must remain immutable");
    assert.equal(invSpecialMap.has(invPs[1]), false, "Code block must never have special AI 'body' override");
    assert.equal(invSpecialMap.has(invPs[2]), false, "Equation block must never have special AI 'body' override");
    assert.equal(invSpecialMap.has(invPs[3]), false, "TOC entry must never have special AI 'body' override");
    assert.equal(invDecMap.get(invPs[1]).textPatches?.length ?? 0, 0, "Code block patches must be stripped");
    assert.equal(invDecMap.get(invPs[1]).italicTerms?.length ?? 0, 0, "Code block italicTerms must be stripped");
    assert.equal(invDecMap.get(invPs[4]).pageBreakBefore, true, "Mandatory chapter pageBreakBefore must not be suppressed by AI");
    assert.deepEqual(
      invDecMap.get(invPs[5]).italicTerms,
      ["website"],
      "KBBI safelist words (prototipe, autentikasi, diagram) and 2-letter tokens (id, ui) must be stripped from italicTerms"
    );
    assert.deepEqual(
      invDecMap.get(invPs[5]).textPatches,
      [{ find: "pencatatan ncatatan", replace: "pencatatan" }],
      "Only safe high-confidence duplicated-syllable typo patch should survive; citation & year mutations blocked"
    );
    assert.equal(
      invDecMap.get(invPs[6]).textPatches?.length ?? 0,
      0,
      "Speculative >25% paragraph rewrite without high-confidence typo evidence must be blocked"
    );
  }

  // Test 27: Phase 2 — Colon-label / LAMPIRAN C indent exemption (10/10 score),
  // appendix caption prefixing + single-pass cross-reference sync, verify-fix micro-pass, & eval-ai.mjs --offline
  {
    const skripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    assert.ok(skripsiRule, "skripsi-4433 preset must exist");

    // 1. auditDocx first-line indent exemption on colon-label headers, short code titles & LAMPIRAN C monospace SQL
    const buildExemptionZip = new JSZip();
    buildExemptionZip.file(
      "[Content_Types].xml",
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    const makeTnrPara = (text, extraPPr = "", extraRPr = "") =>
      `<w:p><w:pPr>${extraPPr}</w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/>${extraRPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
    const makeMonoPara = (text) =>
      `<w:p><w:r><w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas" w:cs="Consolas"/><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
    buildExemptionZip.file(
      "word/styles.xml",
      `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`
    );
    buildExemptionZip.file(
      "word/document.xml",
      `<w:document xmlns:w="${W_NS}"><w:body>` +
        makeTnrPara("LAPORAN SKRIPSI SISTEM INFORMASI", `<w:jc w:val="center"/>`, `<w:b/><w:sz w:val="28"/>`) +
        makeTnrPara("Oleh: Budi Santoso", `<w:jc w:val="center"/>`) +
        makeTnrPara("DAFTAR ISI", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("BAB I PENDAHULUAN\t1") +
        makeTnrPara("BAB I PENDAHULUAN", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Penelitian ini menganalisis alur pencatatan barang gudang secara menyeluruh dan terstruktur pada perusahaan manufaktur.", `<w:jc w:val="both"/><w:ind w:firstLine="567"/><w:spacing w:line="360" w:lineRule="auto"/>`) +
        makeTnrPara("Tabel detail_stok_opname: Rincian hasil stok opname per material", `<w:spacing w:line="360" w:lineRule="auto"/>`) +
        makeTnrPara("Nama narasumber: Budi Santoso dari bagian gudang", `<w:spacing w:line="360" w:lineRule="auto"/>`) +
        makeTnrPara("1. Endpoint REST API GET /api/v1/stok", `<w:spacing w:line="360" w:lineRule="auto"/>`) +
        makeTnrPara("LAMPIRAN C", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Query Pemeriksaan Stok Gudang:", `<w:spacing w:line="240" w:lineRule="auto"/>`, `<w:b/>`) +
        makeMonoPara("SELECT id, kode_material, qty_aktual FROM detail_stok_opname WHERE qty_aktual > 0;") +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
        `</w:body></w:document>`
    );
    const exBuf = await buildExemptionZip.generateAsync({ type: "nodebuffer" });
    const { auditAfter: exAudit, doc: exOutDoc } = await runFixAndAudit(exBuf, "exemption-test.docx", skripsiRule);
    assert.equal(
      exAudit.issues.filter((i) => i.id === "first-line-indent" || i.id === "alignment").length,
      0,
      `Colon-label headers, short code titles, and LAMPIRAN C monospace lines must not trigger indent/alignment issues; got: ${JSON.stringify(exAudit.issues)}`
    );
    assert.equal(exAudit.score, 100, `Expected 10/10 (100%) after autoFixDocx on clean colon-label + LAMPIRAN C doc, got ${exAudit.score}%: ${JSON.stringify(exAudit.issues)}`);
    const exOutPs = Array.from(exOutDoc.getElementsByTagNameNS(W_NS, "p"));
    const colonPara = exOutPs.find((p) => getParaText(p).includes("Tabel detail_stok_opname:"));
    assert.ok(colonPara, "Colon-label paragraph must remain in output");
    const colonInd = directChild(directChild(colonPara, "pPr"), "ind");
    assert.equal(attrW(colonInd, "firstLine") ?? "0", "0", "Colon-label paragraph must NOT receive 1cm first-line indent");

    // 2. renumberCaptions("per-chapter"): Appendix prefixing (A.1 / B.1) + collision-free single-pass cross-reference sync
    const capSyncZip = new JSZip();
    capSyncZip.file(
      "[Content_Types].xml",
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    capSyncZip.file(
      "word/styles.xml",
      `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`
    );
    const simpleTbl = (txt) =>
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t xml:space="preserve">${txt}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
    capSyncZip.file(
      "word/document.xml",
      `<w:document xmlns:w="${W_NS}"><w:body>` +
        makeTnrPara("DAFTAR TABEL", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Tabel 4 Ringkasan Penjualan\t12") +
        makeTnrPara("BAB III ANALISIS SISTEM", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Tabel 1 Struktur Data", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        simpleTbl("Kolom A") +
        makeTnrPara("Tabel 2 Alur Masuk", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        simpleTbl("Kolom B") +
        makeTnrPara("Tabel 4 Ringkasan Penjualan", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        simpleTbl("Kolom C") +
        makeTnrPara("Hasil transaksi dapat dilihat pada Tabel 4 dan struktur dasar pada Tabel 1 maupun Tabel 2.") +
        makeTnrPara("BAB IV PERANCANGAN", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Tabel 48 Entitas User", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        simpleTbl("User") +
        makeTnrPara("Tabel 59 Entitas Order", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        simpleTbl("Order") +
        makeTnrPara("Rincian struktur tercantum pada Tabel 48 sampai Tabel 59 sedangkan arsitektur pada Gambar 2 dan lampiran pada Tabel 68.") +
        makeTnrPara("BAB VII IMPLEMENTASI", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Gambar 2 Arsitektur Sistem", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        makeTnrPara("LAMPIRAN A DOKUMEN PENDUKUNG", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Tabel 65 Data Mentah", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        simpleTbl("Mentah") +
        makeTnrPara("Gambar 10 Foto Gudang", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        makeTnrPara("LAMPIRAN B HASIL PENGUJIAN", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeTnrPara("Tabel 68 Rekap Pengujian", `<w:pStyle w:val="Caption"/>`, `<w:b/>`) +
        simpleTbl("Sesuai Tabel 68") +
        makeTnrPara("LAMPIRAN C KODE SQL", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
        makeMonoPara("-- Komentar SQL Tabel 4 dan Tabel 68 tidak boleh berubah") +
        `</w:body></w:document>`
    );
    const capSyncBuf = await capSyncZip.generateAsync({ type: "nodebuffer" });
    const capSyncBlob = new Blob([capSyncBuf], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const renumRes = await renumberCaptions(capSyncBlob, "per-chapter");
    assert.ok(renumRes.updatedCount >= 6, `Expected >=6 caption updates, got ${renumRes.updatedCount}`);
    assert.ok(renumRes.updatedReferencesCount >= 6, `Expected >=6 cross-reference updates, got ${renumRes.updatedReferencesCount}`);

    const renumZip = await JSZip.loadAsync(Buffer.from(await renumRes.blob.arrayBuffer()));
    const renumDoc = parser.parseFromString(await renumZip.file("word/document.xml").async("text"), "application/xml");
    const renumParaTexts = Array.from(renumDoc.getElementsByTagNameNS(W_NS, "p")).map((p) => getParaText(p));
    assert.ok(renumParaTexts.includes("Tabel 4 Ringkasan Penjualan\t12"), "TOC entry must stay untouched");
    assert.ok(renumParaTexts.includes("Tabel 3.3 Ringkasan Penjualan"), "BAB III caption updated to Tabel 3.3");
    assert.ok(renumParaTexts.includes("Tabel A.1 Data Mentah"), "LAMPIRAN A table updated to Tabel A.1");
    assert.ok(renumParaTexts.includes("Gambar A.1 Foto Gudang"), "LAMPIRAN A figure updated to Gambar A.1");
    assert.ok(renumParaTexts.includes("Tabel B.1 Rekap Pengujian"), "LAMPIRAN B table updated to Tabel B.1");
    assert.ok(renumParaTexts.includes("Gambar 7.1 Arsitektur Sistem"), "BAB VII figure updated to Gambar 7.1");
    assert.ok(
      renumParaTexts.some((t) => t.includes("pada Tabel 3.3 dan struktur dasar pada Tabel 3.1 maupun Tabel 3.2.")),
      `Prose single-pass cross-reference failed on Tabel 1/2/4: ${JSON.stringify(renumParaTexts)}`
    );
    assert.ok(
      renumParaTexts.some((t) => t.includes("pada Tabel 4.1 sampai Tabel 4.2 sedangkan arsitektur pada Gambar 7.1 dan lampiran pada Tabel B.1.")),
      `Prose single-pass range + appendix ref failed: ${JSON.stringify(renumParaTexts)}`
    );
    assert.ok(
      renumParaTexts.includes("Sesuai Tabel B.1"),
      "Non-code table cell cross-reference must update to Tabel B.1"
    );
    assert.ok(
      renumParaTexts.includes("-- Komentar SQL Tabel 4 dan Tabel 68 tidak boleh berubah"),
      "Monospace SQL comment must never be mutated by cross-reference sync"
    );

    // 3. Closed-loop "verify-fix" route limit, model routing, and client micro-pass
    // 3a. > 12 paragraphs rejected with 413
    const over12Req = new Request("http://127.0.0.1/api/ai-analyze", {
      method: "POST",
      headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.27.1" },
      body: JSON.stringify({
        mode: "verify-fix",
        paragraphs: Array.from({ length: MAX_VERIFY_FIX_PARAGRAPHS + 1 }, (_, idx) => ({
          index: idx,
          text: `Paragraf suspect nomor ${idx}`,
          localRole: "body",
        })),
      }),
    });
    const over12Res = await aiAnalyzePost(over12Req);
    assert.equal(over12Res.status, 413, "verify-fix must reject > 12 paragraphs with HTTP 413");

    // 3b. Valid <=12 verify-fix on default free tier routes first to gemini-3.8-flash with thinkingLevel LOW
    const savedKeysEnv = process.env.GEMINI_API_KEYS;
    const savedKeyEnv = process.env.GEMINI_API_KEY;
    const savedTierEnv = process.env.GEMINI_API_TIER;
    const savedStructuralEnv = process.env.GEMINI_STRUCTURAL_MODEL;
    const savedBatchEnv = process.env.GEMINI_BATCH_MODEL;
    const savedModelEnv = process.env.GEMINI_MODEL;
    const savedFetch = globalThis.fetch;
    try {
      modelCooldownUntil.clear();
      delete process.env.GEMINI_API_KEYS;
      delete process.env.GEMINI_API_TIER;
      delete process.env.GEMINI_STRUCTURAL_MODEL;
      delete process.env.GEMINI_BATCH_MODEL;
      delete process.env.GEMINI_MODEL;
      process.env.GEMINI_API_KEY = "AIzaSyVerifyFixMockKey1234567890";
      const capturedUrls = [];
      const capturedBodies = [];
      globalThis.fetch = async (url, init) => {
        capturedUrls.push(String(url));
        if (init?.body) capturedBodies.push(JSON.parse(String(init.body)));
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        paragraphDecisions: [
                          {
                            index: 2,
                            italicTerms: ["General Manager"],
                          },
                        ],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const vReq = new Request("http://127.0.0.1/api/ai-analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.27.2" },
        body: JSON.stringify({
          mode: "verify-fix",
          paragraphs: [
            {
              index: 2,
              text: "Jabatan General Manager memimpin evaluasi operasional harian.",
              localRole: "body",
              neighborBefore: "BAB I PENDAHULUAN",
              neighborAfter: "Hasil evaluasi dicatat harian.",
              issueHint: "partial-italic: General Manager",
            },
          ],
        }),
      });
      const vRes = await aiAnalyzePost(vReq);
      assert.equal(vRes.status, 200);
      const vJson = await vRes.json();
      assert.ok(
        capturedUrls[0]?.includes("gemini-3.7-flash"),
        `Expected verify-fix free tier first model to be gemini-3.7-flash, got ${capturedUrls[0]}`
      );
      assert.equal(vJson.tier, "free");
      assert.equal(vJson.modelUsed, "gemini-3.7-flash");
      assert.equal(
        capturedBodies[0]?.generationConfig?.thinkingConfig?.thinkingBudget,
        512,
        "verify-fix on gemini-3.7-flash must pass thinkingBudget 512"
      );
      assert.equal(vJson.paragraphDecisions?.[0]?.italicTerms?.[0], "General Manager");

      // 3c. Client runVerifyFixMicroPass: skips (0 fetches) when clean, fires when partial-italic remains
      capturedUrls.length = 0;
      const cleanPriorAi = {
        documentLanguage: "id",
        detectedProperNouns: [],
        bab1StartIndex: 1,
        paragraphDecisions: [],
        roleSuggestions: [],
        source: "ai",
      };
      const cleanSkipRes = await runVerifyFixMicroPass(
        new Blob([exBuf], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }),
        new Blob([exBuf], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }),
        skripsiRule,
        cleanPriorAi,
        { score: 100, issues: [], stats: exAudit.stats }
      );
      assert.equal(cleanSkipRes, null, "Micro-pass must return null and skip API call when afterReport is 100% clean");
      assert.equal(capturedUrls.length, 0, "Zero fetch calls allowed when afterReport has no issues");

      // Now construct a doc with partial-italic General Manager ("General" upright, "Manager" italic)
      const partialZip = new JSZip();
      partialZip.file(
        "[Content_Types].xml",
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
      );
      partialZip.file(
        "word/styles.xml",
        `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style></w:styles>`
      );
      partialZip.file(
        "word/document.xml",
        `<w:document xmlns:w="${W_NS}"><w:body>` +
          makeTnrPara("BAB I PENDAHULUAN", `<w:pStyle w:val="Heading1"/>`, `<w:b/>`) +
          `<w:p><w:pPr><w:jc w:val="both"/><w:ind w:firstLine="567"/><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>` +
          `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t xml:space="preserve">Jabatan General </w:t></w:r>` +
          `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:i/></w:rPr><w:t xml:space="preserve">Manager</w:t></w:r>` +
          `<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t xml:space="preserve"> memimpin tim operasional gudang secara langsung setiap hari kerja.</w:t></w:r></w:p>` +
          `</w:body></w:document>`
      );
      const partialBuf = await partialZip.generateAsync({ type: "nodebuffer" });
      const partialFile = new File([partialBuf], "partial-italic.docx", {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
      const initialFixedBlob = await autoFixDocx(partialFile, skripsiRule, {
        mode: "ai",
        aiAnalysis: {
          documentLanguage: "id",
          detectedProperNouns: [],
          bab1StartIndex: 0,
          paragraphDecisions: [{ index: 1, role: "body", italicTerms: [] }],
          roleSuggestions: [],
          source: "ai",
        },
      });
      const afterPartialReport = await auditDocx(
        new File([await initialFixedBlob.arrayBuffer()], "partial_rapi.docx", {
          type: initialFixedBlob.type,
        }),
        skripsiRule
      );

      let clientCallBody = null;
      globalThis.fetch = async (_url, init) => {
        clientCallBody = JSON.parse(String(init?.body ?? "{}"));
        return new Response(
          JSON.stringify({
            model: "gemini-3.7-flash",
            documentLanguage: "id",
            detectedProperNouns: [],
            paragraphDecisions: [
              {
                index: clientCallBody.paragraphs?.[0]?.index ?? 1,
                italicTerms: ["General Manager"],
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const microRes = await runVerifyFixMicroPass(
        partialFile,
        initialFixedBlob,
        skripsiRule,
        {
          documentLanguage: "id",
          detectedProperNouns: [],
          bab1StartIndex: 0,
          paragraphDecisions: [{ index: 1, role: "body", italicTerms: [] }],
          roleSuggestions: [],
          source: "ai",
        },
        afterPartialReport.issues.some((i) => i.id === "foreign-italic")
          ? afterPartialReport
          : {
              ...afterPartialReport,
              issues: [
                ...afterPartialReport.issues,
                { id: "foreign-italic", category: "EYD", title: "Partial italic", description: "", severity: "warning" },
              ],
            }
      );
      assert.ok(microRes, "runVerifyFixMicroPass must detect partial-italic General Manager and return merged AI analysis");
      assert.equal(clientCallBody?.mode, "verify-fix");
      assert.ok(clientCallBody?.paragraphs?.length <= MAX_VERIFY_FIX_PARAGRAPHS);

      const finalBlob = await autoFixDocx(partialFile, skripsiRule, {
        mode: "ai",
        aiAnalysis: microRes.aiAnalysis,
      });
      const finalAudit = await auditDocx(
        new File([await finalBlob.arrayBuffer()], "final_rapi.docx", { type: finalBlob.type }),
        skripsiRule,
        { mode: "ai", aiAnalysis: microRes.aiAnalysis }
      );
      assert.equal(
        finalAudit.issues.filter((i) => i.id === "foreign-italic").length,
        0,
        `Re-running autoFixDocx with verify-fix decision must resolve General Manager italicization; got ${JSON.stringify(finalAudit.issues)}`
      );
    } finally {
      globalThis.fetch = savedFetch;
      if (savedKeysEnv === undefined) delete process.env.GEMINI_API_KEYS;
      else process.env.GEMINI_API_KEYS = savedKeysEnv;
      if (savedKeyEnv === undefined) delete process.env.GEMINI_API_KEY;
      else process.env.GEMINI_API_KEY = savedKeyEnv;
      if (savedTierEnv === undefined) delete process.env.GEMINI_API_TIER;
      else process.env.GEMINI_API_TIER = savedTierEnv;
      if (savedStructuralEnv === undefined) delete process.env.GEMINI_STRUCTURAL_MODEL;
      else process.env.GEMINI_STRUCTURAL_MODEL = savedStructuralEnv;
      if (savedBatchEnv === undefined) delete process.env.GEMINI_BATCH_MODEL;
      else process.env.GEMINI_BATCH_MODEL = savedBatchEnv;
      if (savedModelEnv === undefined) delete process.env.GEMINI_MODEL;
      else process.env.GEMINI_MODEL = savedModelEnv;
    }

    // 4. scripts/eval-ai.mjs --offline must exit 0 and pass 16/16
    const evalOut = execFileSync(
      process.execPath,
      [path.join(PROJECT_ROOT, "scripts/eval-ai.mjs"), "--offline"],
      { encoding: "utf8" }
    );
    assert.ok(
      evalOut.includes("16/16 passed (--offline)"),
      `Expected scripts/eval-ai.mjs --offline to report 16/16 passed, got:\n${evalOut}`
    );
  }

  // Test 28: List-item typography, hanging indent, manual marker->tab conversion,
  // <w:numPr> classification (long multi-sentence), word/numbering.xml sync & preview extraction
  {
    const skripsiRule = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    assert.ok(skripsiRule, "skripsi-4433 preset must exist");

    const buildListZip = new JSZip();
    buildListZip.file(
      "[Content_Types].xml",
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>`
    );
    buildListZip.file(
      "word/styles.xml",
      `<w:styles xmlns:w="${W_NS}">` +
        `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:ind w:left="480" w:hanging="480"/><w:outlineLvl w:val="1"/></w:pPr></w:style>` +
        `<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>` +
        `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/></w:style>` +
        `</w:styles>`
    );
    buildListZip.file(
      "word/numbering.xml",
      `<w:numbering xmlns:w="${W_NS}">` +
        `<w:abstractNum w:abstractNumId="1">` +
        `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading1"/><w:lvlText w:val="%1"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl>` +
        `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading2"/><w:lvlText w:val="%1.%2"/><w:pPr><w:ind w:left="480" w:hanging="480"/></w:pPr></w:lvl>` +
        `</w:abstractNum>` +
        `<w:abstractNum w:abstractNumId="2">` +
        `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:suff w:val="space"/><w:lvlText w:val="\uF0B7"/><w:pPr><w:ind w:left="1440" w:hanging="720"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol" w:hAnsi="Symbol"/><w:color w:val="0000FF"/><w:sz w:val="20"/></w:rPr></w:lvl>` +
        `</w:abstractNum>` +
        `<w:abstractNum w:abstractNumId="3">` +
        `<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:suff w:val="space"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="900" w:hanging="240"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="FF0000"/><w:sz w:val="20"/></w:rPr></w:lvl>` +
        `<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:suff w:val="space"/><w:lvlText w:val="%2."/><w:pPr><w:ind w:left="1200" w:hanging="240"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/></w:rPr></w:lvl>` +
        `</w:abstractNum>` +
        `<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>` +
        `<w:num w:numId="2"><w:abstractNumId w:val="2"/></w:num>` +
        `<w:num w:numId="3"><w:abstractNumId w:val="3"/></w:num>` +
        `</w:numbering>`
    );

    const makeParaXml = (text, pPrInner = "", bold = false) =>
      `<w:p>${pPrInner ? `<w:pPr>${pPrInner}</w:pPr>` : ""}<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/>${bold ? "<w:b/>" : ""}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

    buildListZip.file(
      "word/document.xml",
      `<w:document xmlns:w="${W_NS}"><w:body>` +
        makeParaXml("LAPORAN SKRIPSI SISTEM INFORMASI", `<w:jc w:val="center"/>`, true) +
        makeParaXml("Oleh: Budi Santoso", `<w:jc w:val="center"/>`) +
        makeParaXml("DAFTAR ISI", `<w:pStyle w:val="Heading1"/>`, true) +
        makeParaXml("BAB I PENDAHULUAN\t1") +
        makeParaXml("BAB I PENDAHULUAN", `<w:pStyle w:val="Heading1"/>`, true) +
        makeParaXml("Tujuan", `<w:pStyle w:val="Heading2"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:ind w:left="480" w:hanging="480"/>`, true) +
        makeParaXml("1. Merancang sistem informasi persediaan berbasis web secara terstruktur untuk mendukung operasional perusahaan.", `<w:ind w:firstLine="567"/><w:jc w:val="both"/>`) +
        makeParaXml("3. Merancang antarmuka pengguna yang responsif untuk operator gudang setiap hari kerja.", `<w:ind w:left="720"/><w:jc w:val="both"/>`) +
        makeParaXml("10. Pengujian akurasi laporan stok opname di seluruh gudang cabang perusahaan.", `<w:ind w:left="720"/><w:jc w:val="both"/>`) +
        makeParaXml("10 kaleng cat putih disiapkan sebagai bahan perawatan fasilitas gudang utama pada akhir bulan berjalan.", `<w:jc w:val="both"/>`) +
        makeParaXml("Manfaat", `<w:pStyle w:val="Heading2"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr><w:ind w:left="480" w:hanging="480"/>`, true) +
        makeParaXml("1. Mempermudah pencatatan barang masuk harian secara terkomputerisasi.", `<w:ind w:left="720" w:hanging="360"/>`) +
        makeParaXml("a. Mengurangi kesalahan input manual pada proses penerimaan barang.", `<w:ind w:left="1080" w:hanging="360"/>`) +
        makeParaXml("Kelayakan teknis. Pengujian ini mengevaluasi kesiapan infrastruktur perangkat keras dan perangkat lunak yang digunakan perusahaan secara menyeluruh. Seluruh komponen telah memenuhi standar operasional yang berlaku.", `<w:pStyle w:val="Heading3"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr><w:ind w:left="720" w:firstLine="567"/>`) +
        makeParaXml("Kelayakan operasional. Pelatihan staf administrasi dilakukan secara bertahap sebelum penerapan penuh di lapangan.", `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>`) +
        makeParaXml("Menyusun dokumentasi teknis aplikasi gudang.", `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>`) +
        makeParaXml("Membuat panduan administrator sistem secara lengkap.", `<w:numPr><w:ilvl w:val="1"/><w:numId w:val="3"/></w:numPr>`) +
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="2268" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>` +
        `</w:body></w:document>`
    );

    const listInBuf = await buildListZip.generateAsync({ type: "nodebuffer" });
    const listInFile = new File([listInBuf], "list-typography.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    // Jalankan Mode AI dengan upaya AI palsu yang mencoba menurunkan paragraf <w:numPr> panjang ke "body"
    const fixedListBlob = await autoFixDocx(listInFile, skripsiRule, {
      mode: "ai",
      aiAnalysis: {
        documentLanguage: "id",
        detectedProperNouns: [],
        bab1StartIndex: 4,
        paragraphDecisions: [
          { index: 13, role: "body", italicTerms: [] },
        ],
        roleSuggestions: [],
        source: "ai",
      },
    });
    const fixedListBuf = Buffer.from(await fixedListBlob.arrayBuffer());
    const fixedListAudit = await auditDocx(
      new File([fixedListBuf], "list-typography_rapi.docx", { type: fixedListBlob.type }),
      skripsiRule
    );
    assert.equal(
      fixedListAudit.score,
      100,
      `Document with manual + native lists must score 10/10 (100%), got ${fixedListAudit.score}%: ${JSON.stringify(fixedListAudit.issues)}`
    );

    const listZipOut = await JSZip.loadAsync(fixedListBuf);
    const listDocOut = parser.parseFromString(await listZipOut.file("word/document.xml").async("text"), "application/xml");
    const listNumOut = parser.parseFromString(await listZipOut.file("word/numbering.xml").async("text"), "application/xml");
    const listParas = Array.from(listDocOut.getElementsByTagNameNS(W_NS, "p"));

    const getTabAwareParaText = (p) =>
      directChildren(p, "r")
        .map((r) =>
          Array.from(r.childNodes)
            .filter((c) => c.nodeType === 1)
            .map((c) =>
              c.localName === "t"
                ? c.textContent ?? ""
                : c.localName === "tab"
                  ? " "
                  : ""
            )
            .join("")
        )
        .join("");
    const findP = (frag) => listParas.find((p) => getTabAwareParaText(p).includes(frag));
    const assertListIndTabsSpacing = (p, label, expLeft, expHang, expBefore, expAfter, expMarker = null) => {
      assert.ok(p, `Paragraph missing: ${label}`);
      const pPr = directChild(p, "pPr");
      const ind = directChild(pPr, "ind");
      assert.equal(attrW(ind, "firstLine"), null, `${label}: firstLine must be removed`);
      assert.equal(attrW(ind, "left"), String(expLeft), `${label}: w:left mismatch`);
      assert.equal(attrW(ind, "hanging"), String(expHang), `${label}: w:hanging mismatch`);
      const tabs = directChild(pPr, "tabs");
      const tabDefs = tabs ? directChildren(tabs, "tab") : [];
      assert.ok(
        tabDefs.some((t) => attrW(t, "val") === "left" && attrW(t, "pos") === String(expLeft)),
        `${label}: explicit <w:tab w:val="left" w:pos="${expLeft}"/> required`
      );
      const sp = directChild(pPr, "spacing");
      assert.equal(attrW(sp, "before"), String(expBefore), `${label}: w:before mismatch`);
      assert.equal(attrW(sp, "after"), String(expAfter), `${label}: w:after mismatch`);

      if (expMarker !== null) {
        const runs = directChildren(p, "r");
        assert.ok(runs.length >= 3, `${label}: expected split marker + tab + text runs`);
        assert.equal(getParaTextLikeRun(runs[0]), expMarker, `${label}: first run must be exact marker "${expMarker}"`);
        assert.ok(directChild(runs[1], "tab"), `${label}: second run must contain <w:tab/> immediately after marker`);
        const tabsInPara = directChildren(p, "r").reduce(
          (acc, r) => acc + directChildren(r, "tab").length,
          0
        );
        assert.equal(tabsInPara, 1, `${label}: must have exactly 1 <w:r><w:tab/></w:r>`);
        assert.ok(!getParaTextLikeRun(runs[2]).startsWith(" "), `${label}: text run after <w:tab/> must not keep leading space`);
      }
    };

    // Manual numbered list items
    assertListIndTabsSpacing(findP("1. Merancang"), "manual 1.", 720, 360, 0, 60, "1.");
    assertListIndTabsSpacing(findP("3. Merancang"), "manual 3.", 720, 360, 0, 60, "3.");
    assertListIndTabsSpacing(findP("10. Pengujian"), "manual 10. (3+ chars)", 780, 420, 0, 120, "10.");

    // "10 kaleng ..." must remain a normal body paragraph with 1cm indent & 0 tabs
    const kalengP = findP("10 kaleng");
    assert.ok(kalengP, "10 kaleng body paragraph must exist");
    assert.equal(attrW(directChild(directChild(kalengP, "pPr"), "ind"), "firstLine"), "567", "10 kaleng must be normal indented body paragraph");
    assert.equal(kalengP.getElementsByTagNameNS(W_NS, "tab").length, 0, "10 kaleng must NOT split into <w:tab/>");

    // Nested manual list & native <w:numPr> items (including long multi-sentence Kelayakan teknis.)
    assertListIndTabsSpacing(findP("1. Mempermudah"), "manual outer 1.", 720, 360, 0, 60, "1.");
    assertListIndTabsSpacing(findP("a. Mengurangi"), "nested manual a.", 1080, 360, 0, 60, "a.");
    assertListIndTabsSpacing(findP("Kelayakan teknis."), "native <w:numPr> long multi-sentence bullet", 720, 360, 0, 60, null);
    assertListIndTabsSpacing(findP("Kelayakan operasional."), "native <w:numPr> bullet #2", 720, 360, 0, 60, null);
    assertListIndTabsSpacing(findP("Menyusun dokumentasi"), "native <w:numPr> decimal ilvl=0", 720, 360, 0, 60, null);
    assertListIndTabsSpacing(findP("Membuat panduan"), "native <w:numPr> decimal ilvl=1 (final)", 1080, 360, 0, 120, null);

    // 2x idempotency check: re-running autoFixDocx must NOT duplicate <w:tab/> or alter geometry
    const pass2ListBlob = await autoFixDocx(
      new File([fixedListBuf], "list-pass2.docx", { type: fixedListBlob.type }),
      skripsiRule
    );
    const pass2Zip = await JSZip.loadAsync(Buffer.from(await pass2ListBlob.arrayBuffer()));
    const pass2Doc = parser.parseFromString(await pass2Zip.file("word/document.xml").async("text"), "application/xml");
    const pass2One = Array.from(pass2Doc.getElementsByTagNameNS(W_NS, "p")).find((p) =>
      getTabAwareParaText(p).includes("1. Merancang")
    );
    const pass2TabsCount = directChildren(pass2One, "r").reduce(
      (acc, r) => acc + directChildren(r, "tab").length,
      0
    );
    assert.equal(pass2TabsCount, 1, "2x autoFixDocx must keep strictly 1 <w:r><w:tab/></w:r> on manual list");

    // word/numbering.xml assertions: heading numId="1" untouched; list levels synced with suff="tab", tab num, font & color
    const absNums = Array.from(listNumOut.getElementsByTagNameNS(W_NS, "abstractNum"));
    const abs1 = absNums.find((a) => attrW(a, "abstractNumId") === "1");
    const abs2 = absNums.find((a) => attrW(a, "abstractNumId") === "2");
    const abs3 = absNums.find((a) => attrW(a, "abstractNumId") === "3");
    assert.ok(abs1 && abs2 && abs3, "All 3 abstractNum definitions must remain intact");

    const abs1Lvl1Ind = directChild(directChild(directChildren(abs1, "lvl")[1], "pPr"), "ind");
    assert.equal(attrW(abs1Lvl1Ind, "hanging"), "480", "Heading numbering abstractNumId=1 must remain protected");

    const abs2Lvl0 = directChildren(abs2, "lvl")[0];
    assert.equal(attrW(directChild(abs2Lvl0, "suff"), "val"), "tab", "Bullet level must enforce <w:suff w:val=\"tab\"/>");
    assert.equal(attrW(directChild(directChild(abs2Lvl0, "pPr"), "ind"), "left"), "720");
    assert.equal(attrW(directChild(directChild(abs2Lvl0, "pPr"), "ind"), "hanging"), "360");
    assert.equal(attrW(directChild(directChild(abs2Lvl0, "rPr"), "color"), "val"), "000000");
    assert.equal(attrW(directChild(directChild(abs2Lvl0, "rPr"), "rFonts"), "ascii"), "Symbol", "Bullet symbol font must stay intact");

    const abs3Lvls = directChildren(abs3, "lvl");
    assert.equal(attrW(directChild(abs3Lvls[0], "suff"), "val"), "tab");
    assert.equal(attrW(directChild(directChild(abs3Lvls[0], "pPr"), "ind"), "left"), "720");
    assert.equal(attrW(directChild(directChild(abs3Lvls[0], "pPr"), "ind"), "hanging"), "360");
    assert.ok(
      directChildren(directChild(directChild(abs3Lvls[0], "pPr"), "tabs"), "tab").some(
        (t) => attrW(t, "val") === "num" && attrW(t, "pos") === "720"
      ),
      "Decimal ilvl=0 must set <w:tab w:val=\"num\" w:pos=\"720\"/>"
    );
    assert.equal(attrW(directChild(directChild(abs3Lvls[0], "rPr"), "rFonts"), "ascii"), "Times New Roman");
    assert.equal(attrW(directChild(directChild(abs3Lvls[0], "rPr"), "color"), "val"), "000000");
    assert.equal(attrW(directChild(directChild(abs3Lvls[0], "rPr"), "sz"), "val"), "24");
    assert.equal(attrW(directChild(directChild(abs3Lvls[1], "pPr"), "ind"), "left"), "1080");
    assert.equal(attrW(directChild(directChild(abs3Lvls[1], "pPr"), "ind"), "hanging"), "360");

    // Preview/PDF list extractor verification
    const previewListData = await extractPreviewListFormattingData(fixedListBlob);
    assert.ok(
      previewListData.manualListTabs.some((t) => t.textNorm.startsWith("1. Merancang") && t.hangingPt === 18),
      "Preview extractor must capture manual 1. with 18pt hanging width"
    );
    assert.ok(
      previewListData.manualListTabs.some((t) => t.textNorm.startsWith("10. Pengujian") && t.hangingPt === 21),
      "Preview extractor must capture manual 10. with 21pt hanging width"
    );
    assert.ok(
      !previewListData.manualListTabs.some((t) => t.textNorm.includes("10 kaleng")),
      "Preview extractor must NOT treat '10 kaleng' as a manual list tab"
    );
    assert.ok(
      previewListData.numberingRecords.some((r) => r.text.startsWith("Kelayakan teknis.") && r.prefix === "•" && r.hangingPt === 18),
      "Preview extractor must map PUA bullet \\uF0B7 to Unicode '•' with 18pt hanging width"
    );
    assert.ok(
      previewListData.numberingRecords.some((r) => r.text === "Tujuan" && r.prefix === "1.1" && r.hangingPt === 24),
      "Preview extractor must resolve numbered Heading2 prefix with 24pt hanging width"
    );
  }

  // Test 29: Tiered Model Routing (free vs paid), env overrides (GEMINI_STRUCTURAL_MODEL, GEMINI_BATCH_MODEL),
  // dedup + immediate 429/timeout fallback, maxDuration=60, 400 payload caps, and .env.example docs
  {
    assert.equal(maxDuration, 60, "route.ts must export maxDuration = 60");

    const envExamplePath = path.join(PROJECT_ROOT, ".env.example");
    const envExampleContent = fs.readFileSync(envExamplePath, "utf8");
    for (const documentedVar of [
      "GEMINI_API_KEY",
      "GEMINI_API_TIER",
      "GEMINI_STRUCTURAL_MODEL",
      "GEMINI_BATCH_MODEL",
    ]) {
      assert.ok(
        envExampleContent.includes(documentedVar),
        `.env.example must document ${documentedVar}`
      );
    }

    const prevKey29 = process.env.GEMINI_API_KEY;
    const prevKeys29 = process.env.GEMINI_API_KEYS;
    const prevModel29 = process.env.GEMINI_MODEL;
    const prevTier29 = process.env.GEMINI_API_TIER;
    const prevStructural29 = process.env.GEMINI_STRUCTURAL_MODEL;
    const prevBatch29 = process.env.GEMINI_BATCH_MODEL;
    const prevUseVertex29 = process.env.GEMINI_USE_VERTEX;
    const prevFetch29 = globalThis.fetch;

    try {
      modelCooldownUntil.clear();
      delete process.env.GEMINI_API_KEYS;
      delete process.env.GEMINI_MODEL;
      delete process.env.GEMINI_API_TIER;
      delete process.env.GEMINI_STRUCTURAL_MODEL;
      delete process.env.GEMINI_BATCH_MODEL;
      delete process.env.GEMINI_USE_VERTEX;
      process.env.GEMINI_API_KEY = "AIzaSyTierTestKey29_1234567890";

      // 1. Serverless guardrails: > 60 paragraphs or > 30,000 serialized characters -> HTTP 400
      const resOver60Pass1 = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.1" },
          body: JSON.stringify({
            mode: "pass1-map",
            outline: Array.from({ length: 61 }, (_, i) => ({
              index: i,
              text: `Heading ${i}`,
              localRole: "h2",
            })),
          }),
        })
      );
      assert.equal(resOver60Pass1.status, 400, "pass1-map with 61 outline nodes must return 400");

      const resOver30kBody = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.2" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [
              { index: 0, text: "Paragraf normal.", localRole: "body", extra: "X".repeat(30050) },
            ],
          }),
        })
      );
      assert.equal(resOver30kBody.status, 400, "Serialized request > 30,000 chars must return 400");

      // 2. Default tier === "free" Hybrid Routing:
      //    pass2-audit chain is [gemini-3.5-flash-lite -> gemini-3.7-flash] (fast 1-2s batches first, falls back cleanly on TimeoutError)
      const freePass2Trace = [];
      const freeFallStart = Date.now();
      globalThis.fetch = async (url) => {
        const u = String(url);
        freePass2Trace.push(u);
        if (u.includes("gemini-3.5-flash-lite")) {
          const timeoutErr = new Error("Upstream timeout");
          timeoutErr.name = "TimeoutError";
          throw timeoutErr;
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        paragraphDecisions: [],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };
      const resFreeFallback = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.3" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Paragraf uji fallback cepat.", localRole: "body" }],
          }),
        })
      );
      const elapsedMs = Date.now() - freeFallStart;
      assert.equal(resFreeFallback.status, 200);
      assert.equal(freePass2Trace.length, 2, `Expected exact 2-hop free pass2 chain (3.5-lite -> 3.7-flash), got ${JSON.stringify(freePass2Trace)}`);
      assert.ok(freePass2Trace[0].includes("gemini-3.5-flash-lite"));
      assert.ok(freePass2Trace[1].includes("gemini-3.7-flash"));
      assert.ok(elapsedMs < 1000, `Free tier Pass 2 timeout fallback must not stall; took ${elapsedMs}ms`);
      const jsonFreeFallback = await resFreeFallback.json();
      assert.equal(jsonFreeFallback.tier, "free");
      assert.equal(jsonFreeFallback.modelUsed, "gemini-3.7-flash");

      // 3. GEMINI_API_TIER="paid": pass1/verify-fix start at gemini-3.8-pro -> 3.7-flash -> 3.8-flash; pass2 starts at 3.7-flash -> 3.8-flash -> 3.5-flash-lite
      modelCooldownUntil.clear();
      process.env.GEMINI_API_TIER = "paid";
      const paidModelsHit = [];
      globalThis.fetch = async (url) => {
        const u = String(url);
        const match = u.match(/models\/([^:]+):generateContent/);
        if (match) paidModelsHit.push(match[1]);
        const isPass1 = paidModelsHit.length === 1;
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify(
                        isPass1
                          ? {
                              documentLanguage: "id",
                              coverRange: null,
                              frontMatterRange: null,
                              tocRange: null,
                              bab1StartIndex: 0,
                              bibliographyHeadingIndex: null,
                              appendixHeadingIndex: null,
                              chapterIndices: [0],
                              detectedProperNouns: [],
                            }
                          : {
                              documentLanguage: "id",
                              detectedProperNouns: [],
                              paragraphDecisions: [],
                              editorialWarnings: [],
                            }
                      ),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const resPaidPass1 = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.4" },
          body: JSON.stringify({
            mode: "pass1-map",
            outline: [{ index: 0, text: "BAB I PENDAHULUAN", localRole: "h1" }],
          }),
        })
      );
      const jsonPaidPass1 = await resPaidPass1.json();
      assert.equal(resPaidPass1.status, 200);
      assert.equal(jsonPaidPass1.tier, "paid");
      assert.equal(jsonPaidPass1.modelUsed, "gemini-3.8-pro");

      const resPaidVerify = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.5" },
          body: JSON.stringify({
            mode: "verify-fix",
            paragraphs: [{ index: 0, text: "Uji verify paid.", localRole: "body" }],
          }),
        })
      );
      const jsonPaidVerify = await resPaidVerify.json();
      assert.equal(jsonPaidVerify.tier, "paid");
      assert.equal(jsonPaidVerify.modelUsed, "gemini-3.8-pro");

      const resPaidPass2 = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.6" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji pass2 paid.", localRole: "body" }],
          }),
        })
      );
      const jsonPaidPass2 = await resPaidPass2.json();
      assert.equal(jsonPaidPass2.tier, "paid");
      assert.equal(jsonPaidPass2.modelUsed, "gemini-3.7-flash");
      assert.deepEqual(paidModelsHit, ["gemini-3.8-pro", "gemini-3.8-pro", "gemini-3.7-flash"]);

      // Paid structural chain order trace: 3.8-pro -> 3.7-flash -> 3.8-flash
      modelCooldownUntil.clear();
      const paidStructuralTrace = [];
      globalThis.fetch = async (url) => {
        const match = String(url).match(/models\/([^:]+):generateContent/);
        if (match) paidStructuralTrace.push(match[1]);
        return new Response(
          JSON.stringify({ error: { status: "NOT_FOUND", message: "Trace paid structural" } }),
          { status: 404 }
        );
      };
      await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.6b" },
          body: JSON.stringify({
            mode: "pass1-map",
            outline: [{ index: 0, text: "BAB I", localRole: "h1" }],
          }),
        })
      );
      assert.deepEqual(
        paidStructuralTrace,
        ["gemini-3.8-pro", "gemini-3.7-flash", "gemini-3.8-flash"],
        "Paid structural chain must follow [3.8-pro, 3.7-flash, 3.8-flash]"
      );

      // 4. Deduplicated trimmed env overrides: GEMINI_STRUCTURAL_MODEL & GEMINI_BATCH_MODEL
      modelCooldownUntil.clear();
      process.env.GEMINI_API_TIER = "free";
      process.env.GEMINI_STRUCTURAL_MODEL = "  gemini-3.7-flash  ";
      process.env.GEMINI_BATCH_MODEL = "  gemini-3.5-flash-lite  ";
      const overrideTracePass1 = [];
      const overrideTracePass2 = [];
      globalThis.fetch = async (url, init) => {
        const u = String(url);
        const match = u.match(/models\/([^:]+):generateContent/);
        const model = match ? match[1] : "";
        const bodyObj = JSON.parse(String(init?.body ?? "{}"));
        const userObj = JSON.parse(bodyObj.contents[0].parts[0].text);
        if (Array.isArray(userObj.outline)) {
          overrideTracePass1.push(model);
        } else {
          overrideTracePass2.push(model);
        }
        return new Response(
          JSON.stringify({ error: { status: "NOT_FOUND", message: "Force full chain trace" } }),
          { status: 404 }
        );
      };

      const resTrace1 = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.7" },
          body: JSON.stringify({
            mode: "pass1-map",
            outline: [{ index: 0, text: "BAB I", localRole: "h1" }],
          }),
        })
      );
      assert.equal(resTrace1.status, 502);
      assert.deepEqual(
        overrideTracePass1,
        ["gemini-3.7-flash", "gemini-3.5-flash-lite"],
        "GEMINI_STRUCTURAL_MODEL must be first and deduplicated in free pass1 chain"
      );

      const resTrace2 = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.8" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji batch override.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resTrace2.status, 502);
      assert.deepEqual(
        overrideTracePass2,
        ["gemini-3.5-flash-lite", "gemini-3.7-flash"],
        "GEMINI_BATCH_MODEL must be first and deduplicated in free pass2 chain"
      );

      // 5. Default AI Studio routing + 8-key pool per-key 429 cap on free pass2-audit (3.5-flash-lite x 4 -> 3.7-flash on key#5)
      modelCooldownUntil.clear();
      delete process.env.GEMINI_USE_VERTEX;
      delete process.env.GEMINI_STRUCTURAL_MODEL;
      delete process.env.GEMINI_BATCH_MODEL;
      process.env.GEMINI_API_KEYS = Array.from(
        { length: 8 },
        (_, i) => `AQ.PoolEightKey_${i + 1}_Token`
      ).join(",");
      delete process.env.GEMINI_API_KEY;

      const eightKeyCalls = [];
      globalThis.fetch = async (url, init) => {
        const u = String(url);
        const xKey = init?.headers?.["x-goog-api-key"] ?? "";
        eightKeyCalls.push({ url: u, xKey });
        if (u.includes("gemini-3.5-flash-lite")) {
          return new Response(
            JSON.stringify({ error: { status: "RESOURCE_EXHAUSTED", message: "Quota 429 on pool key" } }),
            { status: 429 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        paragraphDecisions: [],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };
      const resEightKeys = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.9" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji rotasi pool 8 key AI Studio.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resEightKeys.status, 200);
      assert.equal(
        eightKeyCalls.filter((c) => c.url.includes("gemini-3.5-flash-lite")).length,
        4,
        `Expected max 1 + 3 key rotations (4 attempts) on 3.5-flash-lite with 429, got ${JSON.stringify(eightKeyCalls)}`
      );
      assert.equal(eightKeyCalls.length, 5, "Attempt #5 must move to gemini-3.7-flash with Key #5");
      assert.ok(eightKeyCalls[4].url.includes("gemini-3.7-flash"));
      assert.equal(eightKeyCalls[4].xKey, "AQ.PoolEightKey_5_Token");
      assert.equal(
        eightKeyCalls.some((c) => c.url.includes("aiplatform.googleapis.com")),
        false,
        "Default AQ. pool keys must NEVER call aiplatform.googleapis.com when GEMINI_USE_VERTEX unset"
      );
      const jsonEightKeys = await resEightKeys.json();
      assert.equal(jsonEightKeys.keyCount, 8);
      assert.equal(jsonEightKeys.modelUsed, "gemini-3.7-flash");
      assert.equal(jsonEightKeys.activeKeyIndex, 4);
      modelCooldownUntil.clear();

      // 6. Mode-tuned thinkingConfig (thinkingBudget 0 on 3.7 pass2, thinkingBudget 512->LOW on pass1/verify) + AbortSignal.timeout budgets
      delete process.env.GEMINI_API_KEYS;
      process.env.GEMINI_API_KEY = "AIzaSyTimeoutThinkingTestKey29";
      const origAbortTimeout = AbortSignal.timeout;
      const recordedTimeouts = [];
      AbortSignal.timeout = (ms) => {
        recordedTimeouts.push(ms);
        return origAbortTimeout.call(AbortSignal, ms);
      };
      const capturedWarnLogs = [];
      const origWarn = console.warn;
      console.warn = (...args) => capturedWarnLogs.push(args.map((a) => String(a)).join(" "));

      try {
        // 6a. Pass 2 on gemini-3.7-flash sends thinkingBudget: 0; 400 fallback -> thinkingLevel: MINIMAL; free tier timeout = 12_000ms
        process.env.GEMINI_BATCH_MODEL = "gemini-3.7-flash";
        const p2Configs = [];
        globalThis.fetch = async (_url, init) => {
          const genCfg = JSON.parse(String(init?.body ?? "{}")).generationConfig;
          p2Configs.push(genCfg);
          if (genCfg?.thinkingConfig?.thinkingBudget === 0) {
            return new Response(
              JSON.stringify({
                error: { status: "INVALID_ARGUMENT", message: "thinkingBudget not supported" },
              }),
              { status: 400 }
            );
          }
          return new Response(
            JSON.stringify({
              candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], paragraphDecisions: [], editorialWarnings: [] }) }] } }],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };
        const resP2BudgetFallback = await aiAnalyzePost(
          new Request("http://127.0.0.1/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.10" },
            body: JSON.stringify({
              mode: "pass2-audit",
              paragraphs: [{ index: 0, text: "Paragraf pass2 thinkingBudget 0.", localRole: "body" }],
            }),
          })
        );
        delete process.env.GEMINI_BATCH_MODEL;
        assert.equal(resP2BudgetFallback.status, 200);
        assert.equal(p2Configs.length, 2);
        assert.equal(p2Configs[0]?.thinkingConfig?.thinkingBudget, 0);
        assert.equal(p2Configs[1]?.thinkingConfig?.thinkingLevel, "MINIMAL");
        assert.equal(recordedTimeouts[0], 12_000, `free tier pass2 3.7-flash timeout must be 12_000ms, got ${recordedTimeouts[0]}`);

        // 6b. pass1-map (32_000ms, thinkingBudget: 512), verify-fix (28_000ms, thinkingBudget: 512), flash-lite fallback (18_000ms) & same-request non-repeat check
        recordedTimeouts.length = 0;
        capturedWarnLogs.length = 0;
        const seenPass1Urls = [];
        const seenPass1Budgets = [];
        globalThis.fetch = async (url, init) => {
          const u = String(url);
          seenPass1Urls.push(u);
          seenPass1Budgets.push(JSON.parse(String(init?.body ?? "{}")).generationConfig?.thinkingConfig?.thinkingBudget);
          if (u.includes("gemini-3.7-flash")) {
            const te = new Error("Timed out");
            te.name = "TimeoutError";
            throw te;
          }
          return new Response(
            JSON.stringify({
              candidates: [
                {
                  content: {
                    parts: [
                      {
                        text: JSON.stringify(
                          u.includes("lite")
                            ? {
                                documentLanguage: "id",
                                coverRange: null,
                                frontMatterRange: null,
                                tocRange: null,
                                bab1StartIndex: 0,
                                bibliographyHeadingIndex: null,
                                appendixHeadingIndex: null,
                                chapterIndices: [0],
                                detectedProperNouns: [],
                                paragraphDecisions: [],
                                editorialWarnings: [],
                              }
                            : {}
                        ),
                      },
                    ],
                  },
                },
              ],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };

        await aiAnalyzePost(
          new Request("http://127.0.0.1/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.11" },
            body: JSON.stringify({
              mode: "pass1-map",
              outline: [{ index: 0, text: "BAB I", localRole: "h1" }],
            }),
          })
        );
        assert.deepEqual(
          recordedTimeouts.slice(0, 2),
          [32_000, 18_000],
          `pass1 free timeouts must be 32_000ms (3.7) -> 18_000ms (lite); got ${JSON.stringify(recordedTimeouts)}`
        );
        assert.equal(seenPass1Budgets[0], 512, "pass1-map on gemini-3.7-flash must send thinkingBudget: 512");
        assert.ok(
          capturedWarnLogs.some((l) => /elapsed=\d+ms/.test(l) && l.includes("Timeout")),
          `console.warn must log elapsed ms on timeout/fallback; got ${JSON.stringify(capturedWarnLogs)}`
        );

        modelCooldownUntil.clear();
        recordedTimeouts.length = 0;
        seenPass1Budgets.length = 0;
        await aiAnalyzePost(
          new Request("http://127.0.0.1/api/ai-analyze", {
            method: "POST",
            headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.12" },
            body: JSON.stringify({
              mode: "verify-fix",
              paragraphs: [{ index: 0, text: "Paragraf verify.", localRole: "body" }],
            }),
          })
        );
        assert.deepEqual(
          recordedTimeouts.slice(0, 2),
          [28_000, 18_000],
          `verify-fix free timeouts must be 28_000ms (3.7) -> 18_000ms (lite); got ${JSON.stringify(recordedTimeouts)}`
        );
        assert.equal(seenPass1Budgets[0], 512, "verify-fix on gemini-3.7-flash must send thinkingBudget: 512");
      } finally {
        AbortSignal.timeout = origAbortTimeout;
        console.warn = origWarn;
      }

      // 7. Model overload cooldown unit + integration policy + same-request non-repeat guarantee:
      // 7a. Cooldown unit helpers demote overloaded models for 60s, preserve last-resort fallback, recover cleanly & prune expired
      const unitCdMap = new Map();
      markModelCooldown(unitCdMap, "gemini-3.5-flash-lite", 10_000, 60_000);
      const duringCooldown = orderModelsWithCooldown(
        unitCdMap,
        ["gemini-3.5-flash-lite", "gemini-3.7-flash"],
        35_000
      );
      assert.deepEqual(duringCooldown.ordered, ["gemini-3.7-flash", "gemini-3.5-flash-lite"]);
      assert.deepEqual(duringCooldown.cooled, ["gemini-3.5-flash-lite"]);
      const afterExpiry = orderModelsWithCooldown(
        unitCdMap,
        ["gemini-3.5-flash-lite", "gemini-3.7-flash"],
        71_000
      );
      assert.deepEqual(afterExpiry.ordered, ["gemini-3.5-flash-lite", "gemini-3.7-flash"]);
      assert.deepEqual(afterExpiry.cooled, []);
      for (let k = 0; k < 40; k++) {
        markModelCooldown(unitCdMap, `gemini-dummy-${k}`, 100_000, 60_000, 32);
      }
      pruneExpiredModelCooldowns(unitCdMap, 100_001, 32);
      assert.ok(unitCdMap.size <= 32, `Cooldown map must stay bounded <= 32; got ${unitCdMap.size}`);

      // 7b. 8-key pool with 503 on free pass2 model #1 (gemini-3.5-flash-lite) MUST try it ONLY ONCE,
      // immediately serve on gemini-3.7-flash, and demote -lite on subsequent request so 3.7-flash is hit first cleanly.
      modelCooldownUntil.clear();
      delete process.env.GEMINI_API_KEY;
      process.env.GEMINI_API_KEYS = Array.from({ length: 8 }, (_, i) => `AIzaPool503_${i + 1}_Key`).join(",");
      const calls503Pool = [];
      globalThis.fetch = async (url, init) => {
        const u = String(url);
        const xKey = init?.headers?.["x-goog-api-key"] ?? "";
        calls503Pool.push({ url: u, xKey });
        if (u.includes("gemini-3.5-flash-lite")) {
          return new Response(
            JSON.stringify({ error: { status: "UNAVAILABLE", message: "lite overloaded globally" } }),
            { status: 503 }
          );
        }
        return new Response(
          JSON.stringify({
            candidates: [{ content: { parts: [{ text: JSON.stringify({ documentLanguage: "id", detectedProperNouns: [], paragraphDecisions: [], editorialWarnings: [] }) }] } }],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };

      const res503First = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.13" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji 503 pool 8 key.", localRole: "body" }],
          }),
        })
      );
      assert.equal(res503First.status, 200);
      assert.equal(
        calls503Pool.filter((c) => c.url.includes("gemini-3.5-flash-lite")).length,
        1,
        `503 on gemini-3.5-flash-lite MUST NOT rotate across 8 keys; got ${JSON.stringify(calls503Pool)}`
      );
      assert.equal(calls503Pool.length, 2);
      assert.ok(calls503Pool[1].url.includes("gemini-3.7-flash"));

      const res503Second = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.14" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Batch lanjutan saat 3.5-flash-lite masih cooldown.", localRole: "body" }],
          }),
        })
      );
      assert.equal(res503Second.status, 200);
      assert.equal(
        calls503Pool.length,
        3,
        `Subsequent batch must hit cooled-prioritized 3.7-flash directly in 1 call; got ${JSON.stringify(calls503Pool)}`
      );
      assert.ok(calls503Pool[2].url.includes("gemini-3.7-flash"));

      // 7c. All-model failure summary (paid 3-model chain) + same-request non-repeat Timeout guarantee
      modelCooldownUntil.clear();
      process.env.GEMINI_API_TIER = "paid";
      const callsAllFailSummary = [];
      globalThis.fetch = async (url, init) => {
        const u = String(url);
        callsAllFailSummary.push({ url: u, xKey: init?.headers?.["x-goog-api-key"] ?? "" });
        if (u.includes("gemini-3.7-flash")) {
          const te = new Error("Timed out");
          te.name = "TimeoutError";
          throw te;
        }
        if (u.includes("gemini-3.8-flash")) {
          return new Response(
            JSON.stringify({ error: { status: "UNAVAILABLE", message: "High load" } }),
            { status: 503 }
          );
        }
        return new Response(
          JSON.stringify({ error: { status: "RESOURCE_EXHAUSTED", message: "Lite quota exceeded" } }),
          { status: 429 }
        );
      };
      const resAllDistinctSummary = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.29.15" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji ringkasan error multi-model ringkas.", localRole: "body" }],
          }),
        })
      );
      assert.equal(resAllDistinctSummary.status, 429);
      const jsonAllDistinct = await resAllDistinctSummary.json();
      assert.equal(
        callsAllFailSummary.filter((c) => c.url.includes("gemini-3.7-flash")).length,
        1,
        "A model timing out in a request must NEVER be attempted more than once in the same request"
      );
      assert.ok(
        callsAllFailSummary.some((c) => c.url.includes("gemini-3.5-flash-lite")),
        "Final safety net gemini-3.5-flash-lite MUST always be attempted"
      );
      assert.equal(
        jsonAllDistinct.attemptErrors.filter((e) => e.includes("gemini-3.7-flash: Timeout")).length,
        1,
        `Error log must never repeat gemini-3.7-flash: Timeout; got ${JSON.stringify(jsonAllDistinct.attemptErrors)}`
      );
      assert.ok(
        jsonAllDistinct.reason.includes("gemini-3.7-flash: Timeout") &&
          jsonAllDistinct.reason.includes("gemini-3.8-flash: 503 (padat)") &&
          jsonAllDistinct.reason.includes("gemini-3.5-flash-lite: 429 (kuota)") &&
          !/\[key#\d+\]/.test(jsonAllDistinct.reason),
        `Failure summary must list distinct models cleanly without key# repetition; got ${jsonAllDistinct.reason}`
      );

      // 8. Verify scripts/eval-ai.mjs supports ../.env & ../.env.local lookup
      const evalScriptSrc = fs.readFileSync(path.join(PROJECT_ROOT, "scripts/eval-ai.mjs"), "utf8");
      assert.ok(
        evalScriptSrc.includes('".env.local"') &&
          evalScriptSrc.includes('".env"') &&
          evalScriptSrc.includes('"../.env.local"') &&
          evalScriptSrc.includes('"../.env"'),
        "scripts/eval-ai.mjs must load keys from .env.local, .env, ../.env.local, and ../.env"
      );
    } finally {
      modelCooldownUntil.clear();
      globalThis.fetch = prevFetch29;
      if (prevKey29 === undefined) delete process.env.GEMINI_API_KEY;
      else process.env.GEMINI_API_KEY = prevKey29;
      if (prevKeys29 === undefined) delete process.env.GEMINI_API_KEYS;
      else process.env.GEMINI_API_KEYS = prevKeys29;
      if (prevModel29 === undefined) delete process.env.GEMINI_MODEL;
      else process.env.GEMINI_MODEL = prevModel29;
      if (prevTier29 === undefined) delete process.env.GEMINI_API_TIER;
      else process.env.GEMINI_API_TIER = prevTier29;
      if (prevStructural29 === undefined) delete process.env.GEMINI_STRUCTURAL_MODEL;
      else process.env.GEMINI_STRUCTURAL_MODEL = prevStructural29;
      if (prevBatch29 === undefined) delete process.env.GEMINI_BATCH_MODEL;
      else process.env.GEMINI_BATCH_MODEL = prevBatch29;
      if (prevUseVertex29 === undefined) delete process.env.GEMINI_USE_VERTEX;
      else process.env.GEMINI_USE_VERTEX = prevUseVertex29;
    }
  }

  // Test 30: Comprehensive Template Fidelity, Mode Murni + AI Mode, Sistematika Outline & Daftar Lampiran Guards
  {
    const parser = new DOMParser();

    // 30a. Sistematika Penulisan & DAFTAR LAMPIRAN deterministic + AI override guards
    const sisZip = new JSZip();
    sisZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    sisZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    sisZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    const sisParas = [
      `SKRIPSI PENELITIAN SISTEM INFORMASI`,
      `Disusun untuk memenuhi syarat kelulusan`,
      `UNIVERSITAS NUSANTARA`,
      `2025`,
      `DAFTAR LAMPIRAN`,
      ...Array.from({ length: 9 }, (_, i) => `LAMPIRAN ${i + 1}: Dokumen Pendukung Ke-${i + 1}`),
      `__PAGE_BREAK__`,
      `BAB 1 PENDAHULUAN`,
      `1.3 Sistematika Penulisan`,
      `BAB V PENUTUP BERISI KESIMPULAN DAN SARAN BERDASARKAN HASIL PROYEK.`,
      `Bab 2 menjelaskan arsitektur perangkat lunak serta alur integrasi service.`,
      `LAMPIRAN 1: Surat Keterangan Pelaksanaan Proyek`,
      `Dokumen ini ditandatangani oleh pihak terkait setelah penyelesaian proyek.`,
    ];
    const sisXmlBody = sisParas
      .map((t) =>
        t === "__PAGE_BREAK__"
          ? `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`
          : `<w:p><w:r><w:t>${t}</w:t></w:r></w:p>`
      )
      .join("");
    sisZip.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${sisXmlBody}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`
    );
    const sisFile = new File([await sisZip.generateAsync({ type: "nodebuffer" })], "sis-lampiran.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    const sisDocParsed = parser.parseFromString(
      await sisZip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const sisStylesParsed = parser.parseFromString(
      await sisZip.file("word/styles.xml").async("text"),
      "application/xml"
    );
    const sisStyleCtx = parseStylesContext(sisStylesParsed);
    const baseSkripsi = FORMAT_PRESETS.find((r) => r.id === "skripsi-4433");
    const sisRule = {
      ...baseSkripsi,
      headings: { ...baseSkripsi.headings, chapterNumbering: "arabic" },
    };
    const sisBlocks = classifyDocumentBlocks(
      Array.from(sisDocParsed.getElementsByTagNameNS(W_NS, "body")[0].childNodes).filter(
        (n) => n.nodeType === 1
      ),
      sisRule,
      sisStyleCtx
    );
    const getBlkBySubstr = (sub) => sisBlocks.find((b) => b.text.includes(sub));
    for (let k = 1; k <= 9; k++) {
      const lb = getBlkBySubstr(`LAMPIRAN ${k}: Dokumen Pendukung`);
      assert.ok(lb, `Expected index LAMPIRAN ${k}`);
      assert.ok(
        lb.role === "toc-entry" || lb.role === "list",
        `Index LAMPIRAN ${k} under DAFTAR LAMPIRAN must be toc-entry/list, got ${lb.role}`
      );
    }
    const sisBab5Blk = getBlkBySubstr("BAB V PENUTUP BERISI");
    assert.ok(
      sisBab5Blk && sisBab5Blk.role !== "h1",
      `Sistematika 'BAB V PENUTUP BERISI ... .' must never classify as h1; got ${sisBab5Blk?.role}`
    );
    const sisBab2Blk = getBlkBySubstr("Bab 2 menjelaskan");
    assert.ok(
      sisBab2Blk && sisBab2Blk.role !== "h1",
      `Sistematika 'Bab 2 menjelaskan ... .' must never classify as h1; got ${sisBab2Blk?.role}`
    );
    const realAppendixBlk = getBlkBySubstr("LAMPIRAN 1: Surat Keterangan");
    assert.equal(
      realAppendixBlk?.role,
      "h1",
      `Actual appendix 'LAMPIRAN 1: Surat Keterangan' followed by body prose after break must classify as h1; got ${realAppendixBlk?.role}`
    );

    // Even if AI Pass 1/2 tries to promote Sistematika & Daftar Lampiran index items into heading1 + pageBreakBefore:
    const sisIndexMap = new Map();
    sisBlocks.forEach((b, idx) => sisIndexMap.set(b.text.trim(), idx));
    const maliciousAi = {
      source: "ai",
      documentLanguage: "id",
      modelUsed: "gemini-3.7-flash",
      batchesCompleted: 1,
      batchesTotal: 1,
      detectedProperNouns: [],
      documentMap: {
        coverRange: [0, 3],
        frontMatterRange: [4, 13],
        chapterIndices: [
          sisIndexMap.get("BAB 1 PENDAHULUAN"),
          sisIndexMap.get("BAB V PENUTUP BERISI KESIMPULAN DAN SARAN BERDASARKAN HASIL PROYEK."),
          sisIndexMap.get("LAMPIRAN 3: Dokumen Pendukung Ke-3"),
        ].filter((v) => typeof v === "number"),
      },
      paragraphDecisions: Array.from(sisIndexMap.entries())
        .filter(([txt]) => txt.includes("LAMPIRAN") || txt.includes("BAB V PENUTUP") || txt.includes("Bab 2"))
        .map(([txt, index]) => ({
          index,
          role: "heading1",
          pageBreakBefore: true,
          alignment: "center",
          italicTerms: [],
          excludeTerms: [],
          textPatches:
            txt.includes("BAB V PENUTUP")
              ? [{ find: "PROYEK.", replace: "PROYEK!" }]
              : [],
        })),
      roleSuggestions: [],
      editorialWarnings: [],
    };
    const fixedSisBlob = await autoFixDocx(sisFile, sisRule, {
      mode: "ai",
      autoCorrectStructure: true,
      aiAnalysis: maliciousAi,
    });
    const fixedSisDoc = parser.parseFromString(
      await (await JSZip.loadAsync(await fixedSisBlob.arrayBuffer())).file("word/document.xml").async("text"),
      "application/xml"
    );
    const fixedSisParas = directChildren(fixedSisDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
    for (const checkText of [
      "BAB 5 PENUTUP BERISI",
      "Bab 2 menjelaskan",
      "LAMPIRAN 1: Dokumen Pendukung Ke-1",
      "LAMPIRAN 3: Dokumen Pendukung Ke-3",
      "LAMPIRAN 9: Dokumen Pendukung Ke-9",
    ]) {
      const pEl = fixedSisParas.find((p) => getParaText(p).includes(checkText));
      assert.ok(pEl, `Expected paragraph '${checkText}' in output`);
      const pPr = directChild(pEl, "pPr");
      const pStyle = attrW(directChild(pPr, "pStyle"), "val") ?? "";
      assert.notEqual(pStyle, "Heading1", `'${checkText}' must NEVER get Heading1 even under AI override`);
      assert.equal(Boolean(pPr && directChild(pPr, "pageBreakBefore")), false, `'${checkText}' must NEVER get pageBreakBefore`);
    }
    const realAppOut = fixedSisParas.find((p) =>
      getParaText(p).toUpperCase().includes("LAMPIRAN 1: SURAT KETERANGAN")
    );
    assert.ok(realAppOut, "Expected actual appendix paragraph after break in output");
    assert.equal(
      attrW(directChild(directChild(realAppOut, "pPr"), "pStyle"), "val"),
      "Heading1",
      "Actual appendix after break must receive Heading1"
    );

    // 30b. Full Template Extraction + Faithful Application + Mode Murni Strict Guard
    const tplZip = new JSZip();
    tplZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`
    );
    tplZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    tplZip.file(
      "word/_rels/document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/></Relationships>`
    );
    tplZip.file(
      "word/header1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}"><w:p><w:r><w:t>TEMPLATE ASLI HEADER</w:t></w:r></w:p></w:hdr>`
    );
    tplZip.file(
      "word/footer1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W_NS}"><w:p><w:r><w:t>TEMPLATE ASLI FOOTER</w:t></w:r></w:p></w:ftr>`
    );
    tplZip.file(
      "word/numbering.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="10"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="BAB %1"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="11"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="10"><w:abstractNumId w:val="10"/></w:num><w:num w:numId="11"><w:abstractNumId w:val="11"/></w:num></w:numbering>`
    );
    // Normal=12pt, line=2.0 (480), after=0; H1 after=48pt (960) w/ numId=10 (decimal BAB %1); H2 before=16pt (320) after=0; ListParagraph line=1.5 (360) after=4pt (80); Caption inherits Normal size (12pt), bold=0, before=3pt (60) after=6pt (120) line=1.15 (276)
    tplZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:jc w:val="both"/><w:ind w:firstLine="709"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="10"/></w:numPr><w:spacing w:before="0" w:after="960"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="320" w:after="0"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto" w:after="80"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="60" w:after="120" w:line="276" w:lineRule="auto"/><w:ind w:firstLine="0"/></w:pPr><w:rPr><w:b w:val="0"/></w:rPr></w:style></w:styles>`
    );
    const tplBodyP = (txt) =>
      `<w:p><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:jc w:val="both"/><w:ind w:firstLine="709"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>${txt}</w:t></w:r></w:p>`;
    const tplDocXml = [
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>`,
      // Trailing/Front instruction section with PETUNJUK PENGGUNAAN TEMPLATE using tiny 9pt & 1.0x spacing -> MUST BE SKIPPED!
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>PETUNJUK PENGGUNAAN TEMPLATE</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:spacing w:line="240" w:lineRule="auto" w:after="200"/><w:ind w:firstLine="283"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="18"/></w:rPr><w:t>Gunakan ukuran kertas A4 dan jangan ubah margin template ini sebelum mengisi bab skripsi.</w:t></w:r></w:p>`,
      // Section 1: Cover (no pgNumType!)
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>LAPORAN KERJA PRAKTIK SISTEM</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Disusun Oleh Budi Santoso</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>UNIVERSITAS TEKNOLOGI 2025</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268" w:header="1417" w:footer="850"/></w:sectPr></w:pPr></w:p>`,
      // Section 2: Front Matter (lowerRoman start="1", LEMBAR PENGESAHAN signature table 12pt)
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>LEMBAR PENGESAHAN</w:t></w:r></w:p>`,
      `<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Menyetujui,</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Mengetahui,</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Dosen Pembimbing</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Penyelia Lapangan</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
      `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268" w:header="1417" w:footer="850"/><w:pgNumType w:fmt="lowerRoman" w:start="1"/></w:sectPr></w:pPr></w:p>`,
      // Section 3: Main Body (BAB 1 arabic, header/footer 2.5cm/1.5cm, 10pt data table, 1.5x list, Caption 12pt non-bold)
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:after="960"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading2"/><w:spacing w:before="320" w:after="0"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>1.1 Latar Belakang</w:t></w:r></w:p>`,
      tplBodyP("Penelitian ini mengembangkan arsitektur integrasi aplikasi akademik berbasis web modern secara sistematis pada perguruan tinggi."),
      tplBodyP("Evaluasi berkelanjutan diterapkan pada setiap lapisan modul backend serta antarmuka pengguna untuk menjamin kehandalan layanan."),
      `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="11"/></w:numPr><w:spacing w:line="360" w:lineRule="auto" w:after="80"/></w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Komponen pertama mencakup validasi berkas masukan.</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>Tabel 1 Spesifikasi Layanan Sistem</w:t></w:r></w:p>`,
      `<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>Kode</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>Layanan</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>SVC-1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>Autentikasi Token</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
      `<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268" w:header="1417" w:footer="850"/><w:pgNumType w:fmt="decimal" w:start="1"/></w:sectPr>`,
      `</w:body></w:document>`,
    ].join("");
    tplZip.file("word/document.xml", tplDocXml);
    const tplFile = new File([await tplZip.generateAsync({ type: "nodebuffer" })], "Template_Kampus_Full.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    const extracted = await extractRuleFromTemplate(tplFile);
    const er = extracted.rule;
    assert.equal(er.autoCorrectStructure, false, "Mode Murni must default to autoCorrectStructure=false");
    assert.equal(er.fontFamily, "Times New Roman", "PETUNJUK PENGGUNAAN TEMPLATE (Calibri 9pt) must be skipped");
    assert.equal(er.fontSizePt, 12, "Body font size must be 12pt (ignoring 9pt instruction page)");
    assert.equal(er.lineSpacing, 2, "Body lineSpacing must be 2.0 (ignoring 1.0x instruction page)");
    assert.equal(er.spaceAfterPt, 0, "Body spaceAfterPt must be 0");
    assert.deepEqual(er.headerFooterCm, { header: 2.5, footer: 1.5 }, "headerFooterCm must extract 2.5cm / 1.5cm");
    assert.equal(er.headings.chapterNumbering, "arabic", "Heading1 decimal BAB %1 + BAB 1 must extract arabic chapterNumbering");
    assert.equal(er.headings.h1AfterPt, 48, "H1 spaceAfter must extract 48pt");
    assert.equal(er.headings.h2BeforePt, 16, "H2 spaceBefore must extract 16pt");
    assert.equal(er.list?.lineSpacing, 1.5, "List lineSpacing must extract 1.5");
    assert.equal(er.list?.spaceAfterPt, 4, "List spaceAfterPt must extract 4pt");
    assert.equal(er.pageNumbering?.frontMatterStart, 1, "Section 2 lowerRoman start=1 with unnumbered Cover must extract frontMatterStart=1");
    assert.equal(er.caption?.fontSizePt, 12, "Caption inheriting Normal size must extract 12pt (not 10pt)");
    assert.equal(er.caption?.bold, false, "Non-bold Caption must extract bold=false");
    assert.equal(er.caption?.spaceBeforePt, 3, "Caption spaceBeforePt must extract 3pt");
    assert.equal(er.caption?.spaceAfterPt, 6, "Caption spaceAfterPt must extract 6pt");
    assert.equal(er.caption?.lineSpacing, 1.15, "Caption lineSpacing must extract 1.15");
    assert.equal(er.table?.fontSizePt, 10, "Signature table (12pt) must be excluded from data table font voting (10pt)");

    // Build a dirty user report with Cover, LEMBAR PENGESAHAN signature table, Roman BAB I, messy H2/list/caption & typo
    const targetZip = new JSZip();
    targetZip.file("[Content_Types].xml", await tplZip.file("[Content_Types].xml").async("text"));
    targetZip.file("_rels/.rels", await tplZip.file("_rels/.rels").async("text"));
    targetZip.file("word/_rels/document.xml.rels", await tplZip.file("word/_rels/document.xml.rels").async("text"));
    targetZip.file("word/header1.xml", await tplZip.file("word/header1.xml").async("text"));
    targetZip.file("word/footer1.xml", await tplZip.file("word/footer1.xml").async("text"));
    targetZip.file("word/numbering.xml", await tplZip.file("word/numbering.xml").async("text"));
    targetZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    targetZip.file(
      "word/document.xml",
      [
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>`,
        `<w:p><w:r><w:t>LAPORAN KERJA PRAKTIK</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>UNIVERSITAS TEKNOLOGI 2025</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr></w:p>`,
        `<w:p><w:r><w:t>LEMBAR PENGESAHAN</w:t></w:r></w:p>`,
        `<w:tbl><w:tr><w:tc><w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Menyetujui,</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Dosen Pembimbing</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
        `<w:p><w:pPr><w:sectPr><w:footerReference w:type="default" r:id="rId4"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I PENDAHULUAN</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1.1 Latar Belakang</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Sistem memanfaatkan metodee validasi dan pipeline modular secara real-time di dalam sistem.</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="11"/></w:numPr></w:pPr><w:r><w:t>Poin evaluasi antarmuka pengguna.</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Gambar 1 Arsitektur Modular Sistem</w:t></w:r></w:p>`,
        `<w:sectPr><w:headerReference w:type="default" r:id="rId3"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`,
        `</w:body></w:document>`,
      ].join("")
    );
    const dirtyTargetFile = new File([await targetZip.generateAsync({ type: "nodebuffer" })], "dirty-target.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    // Mode Murni + AI Mode must keep structure strictly locked (even if autoCorrectStructure: true is passed alongside rule.autoCorrectStructure === false!)
    let strictGuardStats = null;
    const strictGuardAi = {
      source: "ai",
      documentLanguage: "id",
      modelUsed: "gemini-3.7-flash",
      batchesCompleted: 1,
      batchesTotal: 1,
      detectedProperNouns: [],
      documentMap: null,
      paragraphDecisions: [
        {
          index: 7,
          role: "body",
          italicTerms: ["pipeline", "real-time"],
          excludeTerms: [],
          textPatches: [{ find: "metodee", replace: "metode" }],
        },
      ],
      roleSuggestions: [],
      editorialWarnings: [],
    };
    const strictAiBlob = await autoFixDocx(dirtyTargetFile, er, {
      mode: "ai",
      autoCorrectStructure: true,
      aiAnalysis: strictGuardAi,
      onStats: (s) => {
        strictGuardStats = s;
      },
    });
    assert.equal(
      strictGuardStats?.appliedStructureCount ?? -1,
      0,
      `Mode Murni strict rule (autoCorrectStructure=false) in AI Mode must keep structure count = 0; got ${JSON.stringify(strictGuardStats)}`
    );
    assert.ok(
      (strictGuardStats?.typoFixedCount ?? 0) >= 1 && (strictGuardStats?.appliedItalicCount ?? 0) >= 2,
      `Mode Murni strict rule in AI Mode must still fix typos + italics; got ${JSON.stringify(strictGuardStats)}`
    );
    const strictOutZip = await JSZip.loadAsync(await strictAiBlob.arrayBuffer());
    assert.ok(
      (await strictOutZip.file("word/header1.xml").async("text")).includes("TEMPLATE ASLI HEADER"),
      "Mode Murni must leave template header1.xml intact even with AI mode active"
    );

    // Auto-Correct ON against extracted rule must faithfully apply ALL extracted template properties
    const fullAutoRule = { ...er, autoCorrectStructure: true };
    const autoAppliedBlob = await autoFixDocx(dirtyTargetFile, fullAutoRule, {
      autoCorrectStructure: true,
    });
    const outAutoZip = await JSZip.loadAsync(await autoAppliedBlob.arrayBuffer());
    const outAutoDoc = parser.parseFromString(await outAutoZip.file("word/document.xml").async("text"), "application/xml");
    const outAutoStyles = parser.parseFromString(await outAutoZip.file("word/styles.xml").async("text"), "application/xml");
    const outParas = directChildren(outAutoDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");

    const h1Applied = outParas.find((p) => getParaText(p).includes("PENDAHULUAN"));
    assert.ok(getParaText(h1Applied).includes("BAB 1 PENDAHULUAN"), `chapterNumbering=arabic must convert/keep BAB 1; got '${getParaText(h1Applied)}'`);
    assert.equal(attrW(directChild(directChild(h1Applied, "pPr"), "spacing"), "after"), "960", "H1 spacing w:after=960 (48pt) must not be zeroed");

    const h2Applied = outParas.find((p) => getParaText(p).includes("1.1 Latar Belakang"));
    assert.equal(attrW(directChild(directChild(h2Applied, "pPr"), "spacing"), "before"), "320", "H2 spacing w:before=320 (16pt) must not be zeroed");

    const listApplied = outParas.find((p) => getParaText(p).includes("Poin evaluasi antarmuka"));
    const listSp = directChild(directChild(listApplied, "pPr"), "spacing");
    assert.equal(attrW(listSp, "line"), "360", "List line spacing must use extracted 1.5x (360)");
    assert.equal(attrW(listSp, "after"), "80", "List spaceAfter must use extracted 4pt (80)");

    const capApplied = outParas.find((p) => getParaText(p).includes("Gambar 1 Arsitektur Modular Sistem"));
    const capPPr = directChild(capApplied, "pPr");
    assert.equal(attrW(directChild(capPPr, "pStyle"), "val"), "Caption", "Caption must receive pStyle='Caption'");
    const capSp = directChild(capPPr, "spacing");
    assert.equal(attrW(capSp, "before"), "60", "Caption before spacing must honor 3pt (60)");
    assert.equal(attrW(capSp, "after"), "120", "Caption after spacing must honor 6pt (120)");
    assert.equal(attrW(capSp, "line"), "276", "Caption line spacing must honor 1.15x (276)");
    const capR0Pr = directChild(directChildren(capApplied, "r")[0], "rPr");
    assert.equal(attrW(directChild(capR0Pr, "sz"), "val"), "24", "Caption font size must honor 12pt (24)");
    assert.equal(attrW(directChild(capR0Pr, "b"), "val"), "0", "Caption bold=false must set w:b val='0'");

    const outSectPrs = Array.from(outAutoDoc.getElementsByTagNameNS(W_NS, "sectPr"));
    assert.equal(directChild(outSectPrs[0], "pgNumType"), null, "frontMatterStart=1 must NOT add pgNumType on Cover Section 1");
    assert.equal(attrW(directChild(outSectPrs[1], "pgNumType"), "start"), "1", "frontMatterStart=1 must set Section 2 pgNumType start='1'");
    const lastMar = directChild(outSectPrs[outSectPrs.length - 1], "pgMar");
    assert.equal(attrW(lastMar, "header"), "1417", "Section header margin must use extracted 2.5cm (1417)");
    assert.equal(attrW(lastMar, "footer"), "850", "Section footer margin must use extracted 1.5cm (850)");

    const outTbls = directChildren(outAutoDoc.getElementsByTagNameNS(W_NS, "body")[0], "tbl");
    const sigTblP = outTbls[0].getElementsByTagNameNS(W_NS, "p")[0];
    assert.equal(attrW(directChild(directChild(sigTblP, "pPr"), "spacing"), "line"), "360", "Signature table under LEMBAR PENGESAHAN must preserve 1.5x (360) spacing");
    assert.equal(attrW(directChild(directChild(directChildren(sigTblP, "r")[0], "rPr"), "sz"), "val"), "24", "Signature table must preserve body 12pt (24)");

    const listStyleNode = Array.from(outAutoStyles.getElementsByTagNameNS(W_NS, "style")).find((s) => attrW(s, "styleId") === "ListParagraph");
    assert.equal(attrW(directChild(directChild(listStyleNode, "pPr"), "spacing"), "line"), "360", "ListParagraph style must sync to 1.5x (360)");

    const finalAuditExtracted = await auditDocx(
      new File([await autoAppliedBlob.arrayBuffer()], "extracted-applied.docx", {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }),
      fullAutoRule
    );
    assert.equal(
      finalAuditExtracted.score,
      100,
      `Re-audit after extracted template application must pass at 100%; issues: ${JSON.stringify(finalAuditExtracted.issues)}`
    );
  }

  // Test 31: Polish fixes - Mode Murni heading/caption/list fidelity, nested a/b/c sub-lists, inherited Caption size, longest-match foreign phrases, & transient all-503 retry
  {
    const parser = new DOMParser();

    // 31a. Inherited Caption font size stays 12pt when Caption inherits Normal (11pt default) while body is 12pt
    const inhCapZip = new JSZip();
    inhCapZip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    inhCapZip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    inhCapZip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="22"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:jc w:val="both"/></w:pPr><w:rPr><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    inhCapZip.file(
      "word/document.xml",
      [
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:jc w:val="both"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>Penelitian ini menguraikan perancangan arsitektur sistem informasi manajemen gudang menggunakan pendekatan terstruktur dan pengujian terpadu.</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:t>Gambar 1 Arsitektur Sistem Gudang</w:t></w:r></w:p>`,
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>`,
        `</w:body></w:document>`,
      ].join("")
    );
    const inhCapFile = new File([await inhCapZip.generateAsync({ type: "nodebuffer" })], "inherited-caption.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const inhCapExtracted = await extractRuleFromTemplate(inhCapFile);
    assert.equal(inhCapExtracted.rule.fontSizePt, 12, "Body fontSizePt must be 12");
    assert.equal(
      inhCapExtracted.rule.caption?.fontSizePt,
      12,
      "Caption inheriting Normal without explicit w:sz must keep body fontSizePt (12) instead of dropping to 11"
    );

    // 31b. Mode Murni preserves bold headings, assigns missing Heading1..3 / Caption pStyle, & applies list.lineSpacing
    const strictInputZip = new JSZip();
    strictInputZip.file("[Content_Types].xml", await inhCapZip.file("[Content_Types].xml").async("text"));
    strictInputZip.file("_rels/.rels", await inhCapZip.file("_rels/.rels").async("text"));
    strictInputZip.file("word/styles.xml", await inhCapZip.file("word/styles.xml").async("text"));
    strictInputZip.file(
      "word/document.xml",
      [
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>`,
        `<w:p><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>1.1 Latar Belakang</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>1.1.1 Batasan Masalah</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Paragraf penjelasan awal yang singkat tetap mengikuti tipografi template secara konsisten dalam laporan kerja praktik.</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>1. Langkah analisis kebutuhan.</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>5. Penentuan metode pengujian:</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>a. Analisis kebutuhan fungsional.</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>b. Perancangan basis data.</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>6. Evaluasi hasil sistem.</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Gambar 2 Diagram Konteks Sistem</w:t></w:r></w:p>`,
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>`,
        `</w:body></w:document>`,
      ].join("")
    );
    const strictInputFile = new File([await strictInputZip.generateAsync({ type: "nodebuffer" })], "strict-heading-list.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    const strictTemplateRule = {
      ...inhCapExtracted.rule,
      lineSpacing: 2.0,
      headings: {
        ...inhCapExtracted.rule.headings,
        h1Bold: true,
        h1Center: true,
        h3Italic: true,
      },
      list: { lineSpacing: 1.5, spaceAfterPt: 4 },
      autoCorrectStructure: false,
    };
    const strictOutBlob = await autoFixDocx(strictInputFile, strictTemplateRule, {
      autoCorrectStructure: false,
    });
    const strictOutDoc = parser.parseFromString(
      await (await JSZip.loadAsync(await strictOutBlob.arrayBuffer())).file("word/document.xml").async("text"),
      "application/xml"
    );
    const strictParas = directChildren(strictOutDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
    const assertRunBold = (pEl, expectedBold, label) => {
      const r0Pr = directChild(directChildren(pEl, "r")[0], "rPr");
      const bEl = r0Pr ? directChild(r0Pr, "b") : null;
      const isB = bEl !== null && attrW(bEl, "val") !== "0" && attrW(bEl, "val") !== "false";
      assert.equal(isB, expectedBold, `${label} bold must be ${expectedBold}`);
    };
    const sH1 = strictParas.find((p) => getParaText(p).includes("BAB 1 PENDAHULUAN"));
    const sH2 = strictParas.find((p) => getParaText(p).includes("1.1 Latar Belakang"));
    const sH3 = strictParas.find((p) => getParaText(p).includes("1.1.1 Batasan Masalah"));
    const sList = strictParas.find((p) => getParaText(p).includes("Langkah analisis kebutuhan"));
    const sCap = strictParas.find((p) => getParaText(p).includes("Gambar 2 Diagram Konteks"));

    assertRunBold(sH1, true, "Mode Murni H1");
    assertRunBold(sH2, true, "Mode Murni H2");
    assertRunBold(sH3, true, "Mode Murni H3");
    assert.equal(attrW(directChild(directChild(sH1, "pPr"), "pStyle"), "val"), "Heading1", "Mode Murni assigns Heading1 pStyle when missing");
    assert.equal(attrW(directChild(directChild(sH1, "pPr"), "jc"), "val"), "center", "Mode Murni applies h1Center alignment");
    assert.equal(attrW(directChild(directChild(sH2, "pPr"), "pStyle"), "val"), "Heading2", "Mode Murni assigns Heading2 pStyle when missing");
    assert.equal(attrW(directChild(directChild(sH3, "pPr"), "pStyle"), "val"), "Heading3", "Mode Murni assigns Heading3 pStyle when missing");
    const h3R0It = directChild(directChild(directChildren(sH3, "r")[0], "rPr"), "i");
    assert.ok(h3R0It && attrW(h3R0It, "val") !== "0", "Mode Murni H3 applies rule.headings.h3Italic");
    assert.equal(attrW(directChild(directChild(sCap, "pPr"), "pStyle"), "val"), "Caption", "Mode Murni assigns Caption pStyle when missing");
    assert.equal(attrW(directChild(directChild(sList, "pPr"), "spacing"), "line"), "360", "Mode Murni applies list.lineSpacing (1.5x = 360) on list blocks");

    // 31c. Nested a./b. sub-lists following 5. indent at left=1080 in Auto-Correct mode
    const autoListRule = { ...strictTemplateRule, autoCorrectStructure: true };
    const autoListBlob = await autoFixDocx(strictInputFile, autoListRule, {
      autoCorrectStructure: true,
    });
    const autoListDoc = parser.parseFromString(
      await (await JSZip.loadAsync(await autoListBlob.arrayBuffer())).file("word/document.xml").async("text"),
      "application/xml"
    );
    const autoParas = directChildren(autoListDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
    const pNum5 = autoParas.find((p) => getParaText(p).includes("Penentuan metode pengujian"));
    const pSubA = autoParas.find((p) => getParaText(p).includes("Analisis kebutuhan fungsional"));
    const pSubB = autoParas.find((p) => getParaText(p).includes("Perancangan basis data"));
    const pNum6 = autoParas.find((p) => getParaText(p).includes("Evaluasi hasil sistem"));
    assert.equal(attrW(directChild(directChild(pNum5, "pPr"), "ind"), "left"), "720", "Outer list 5. left indent must be 720");
    assert.equal(attrW(directChild(directChild(pSubA, "pPr"), "ind"), "left"), "1080", "Nested sub-list a. after 5. must indent at left=1080");
    assert.equal(attrW(directChild(directChild(pSubB, "pPr"), "ind"), "left"), "1080", "Nested sub-list b. after 5. must indent at left=1080");
    const subATab = directChild(directChild(directChild(pSubA, "pPr"), "tabs"), "tab");
    assert.equal(attrW(subATab, "pos"), "1080", "Nested sub-list a. tab stop must match left=1080");
    assert.equal(attrW(directChild(directChild(pNum6, "pPr"), "ind"), "left"), "720", "Subsequent outer list 6. returns to left=720");

    // 31d. Longest-match whole-phrase foreign italicization
    const samplePhrases = [
      "Role-Based Access Control",
      "Entity-Relationship Diagram",
      "Black-Box Testing",
      "White-Box Testing",
      "Responsive Web Design",
      "System Development Life Cycle",
      "Business Process Model and Notation",
      "Equivalence Partitioning",
      "Boundary Value Analysis",
      "Database Migration",
      "Audit Trail",
      "Safety Stock",
      "CNC Router",
      "Fiber Laser",
      "Make-to-Order",
      "Object-Relational Mapping",
      "Active Record",
      "General Manager",
      "Use Case Diagram",
    ];
    for (const phrase of samplePhrases) {
      const spans = findForeignSpans(`Penerapan ${phrase} sangat membantu dalam proyek ini.`);
      const foundWhole = spans.some((s) => s.term.toLowerCase() === phrase.toLowerCase());
      assert.ok(foundWhole, `Expected whole-phrase foreign span for '${phrase}', got ${JSON.stringify(spans)}`);
    }

    // 31e. Transient all-503 spike waits 1500ms and retries gemini-3.5-flash-lite with next key before succeeding
    const prevKey31 = process.env.GEMINI_API_KEY;
    const prevKeys31 = process.env.GEMINI_API_KEYS;
    const prevTier31 = process.env.GEMINI_API_TIER;
    const prevFetch31 = globalThis.fetch;
    modelCooldownUntil.clear();
    delete process.env.GEMINI_API_KEY;
    delete process.env.GEMINI_API_TIER;
    process.env.GEMINI_API_KEYS = "AIzaAll503FirstKey111,AIzaAll503SecondKey222";
    const spikeCalls = [];
    const spikeStartedAt = Date.now();
    globalThis.fetch = async (url, init) => {
      const u = String(url);
      const xKey = init?.headers?.["x-goog-api-key"] ?? "";
      spikeCalls.push({ url: u, xKey });
      if (spikeCalls.length <= 2) {
        return new Response(
          JSON.stringify({ error: { status: "UNAVAILABLE", message: "Transient spike 503" } }),
          { status: 503 }
        );
      }
      return new Response(
        JSON.stringify({
          candidates: [
            {
              content: {
                parts: [
                  {
                    text: JSON.stringify({
                      documentLanguage: "id",
                      detectedProperNouns: [],
                      paragraphDecisions: [],
                      editorialWarnings: [],
                    }),
                  },
                ],
              },
            },
          ],
        }),
        { status: 200, headers: { "Content-Type": "application/json" } }
      );
    };
    try {
      const resSpikeRetry = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: { "Content-Type": "application/json", "x-forwarded-for": "127.0.31.1" },
          body: JSON.stringify({
            mode: "pass2-audit",
            paragraphs: [{ index: 0, text: "Uji pemulihan spike 503 dengan backoff retry.", localRole: "body" }],
          }),
        })
      );
      const spikeElapsed = Date.now() - spikeStartedAt;
      assert.equal(resSpikeRetry.status, 200, "Transient all-503 spike must recover via final lite retry");
      assert.equal(spikeCalls.length, 3, `Expected 2 initial 503 calls + 1 final lite retry, got ${JSON.stringify(spikeCalls)}`);
      assert.ok(spikeCalls[2].url.includes("gemini-3.5-flash-lite"), "Final 503 retry must target gemini-3.5-flash-lite");
      assert.equal(spikeCalls[2].xKey, "AIzaAll503SecondKey222", "Final 503 retry must rotate to next API key");
      assert.ok(spikeElapsed >= 1350, `Expected >= 1350ms backoff wait before final retry, got ${spikeElapsed}ms`);
      const jsonSpikeRetry = await resSpikeRetry.json();
      assert.equal(jsonSpikeRetry.modelUsed, "gemini-3.5-flash-lite");
      assert.equal(jsonSpikeRetry.activeKeyIndex, 1);
    } finally {
      modelCooldownUntil.clear();
      globalThis.fetch = prevFetch31;
      if (prevKey31 === undefined) delete process.env.GEMINI_API_KEY;
      else process.env.GEMINI_API_KEY = prevKey31;
      if (prevKeys31 === undefined) delete process.env.GEMINI_API_KEYS;
      else process.env.GEMINI_API_KEYS = prevKeys31;
      if (prevTier31 === undefined) delete process.env.GEMINI_API_TIER;
      else process.env.GEMINI_API_TIER = prevTier31;
    }
  }

  // Test 32: Template OOXML fidelity (borderless signature tbl, black data borderColor, LEMBAR PENGESAHAN AI & center/bold guard,
  // cover no-forced-italic, frontMatterAfterPt, split BAB+<br/> merge, H2/H3 hanging tabs, LAMPIRAN->DAFTAR LAMPIRAN)
  // AND Preview fidelity (Preflight isolation CSS, visible-box loading, waitForImages+fonts+1.12x metric calibration, multi-line <br> TOC, DAFTAR TABEL/GAMBAR break)
  console.log("32. Testing template OOXML & preview fidelity guarantees (Part A & Part B)...");
  {
    const DOCX_MIME32 =
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

    // 32a. Template extractor: borderColor, frontMatterAfterPt, h2HangingCm/h3HangingCm from numbering.xml
    const tpl32Zip = new JSZip();
    tpl32Zip.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.numbering+xml"/></Types>`
    );
    tpl32Zip.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    tpl32Zip.file(
      "word/_rels/document.xml.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>`
    );
    tpl32Zip.file(
      "word/numbering.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="20"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="BAB %1"/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading2"/><w:lvlText w:val="%1.%2"/><w:pPr><w:ind w:left="851" w:hanging="851"/></w:pPr></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading3"/><w:lvlText w:val="%1.%2.%3"/><w:pPr><w:ind w:left="851" w:hanging="851"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="20"><w:abstractNumId w:val="20"/></w:num></w:numbering>`
    );
    tpl32Zip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="480" w:lineRule="auto" w:after="0"/><w:jc w:val="both"/></w:pPr><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="0" w:after="960"/><w:jc w:val="center"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="160" w:after="80"/></w:pPr><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style></w:styles>`
    );
    tpl32Zip.file(
      "word/document.xml",
      [
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:after="480"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>KATA PENGANTAR</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Kata pengantar template referensi ini menguraikan tujuan penyusunan dokumen ilmiah bagi mahasiswa tingkat akhir.</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:spacing w:after="960"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1.1 Latar Belakang</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Paragraf isi template ini memastikan konsistensi spasi ganda dan ukuran huruf Times New Roman dua belas pt.</w:t></w:r></w:p>`,
        `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>No</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Deskripsi Data</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Pengujian Sistem Modul Utama</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>`,
        `</w:body></w:document>`,
      ].join("")
    );
    const tpl32File = new File([await tpl32Zip.generateAsync({ type: "nodebuffer" })], "Template_32.docx", {
      type: DOCX_MIME32,
    });
    const ex32 = await extractRuleFromTemplate(tpl32File);
    assert.equal(ex32.rule.table?.borderColor, "000000", "Template table borderColor must extract '000000'");
    assert.equal(ex32.rule.headings.frontMatterAfterPt, 24, "Template frontMatterAfterPt must extract 24pt (480 twips)");
    assert.equal(ex32.rule.headings.h2HangingCm, 1.5, "Template h2HangingCm must extract 1.5cm from numbering.xml");
    assert.equal(ex32.rule.headings.h3HangingCm, 1.5, "Template h3HangingCm must extract 1.5cm from numbering.xml");

    // 32b. Build dirty report & run autoFixDocx (Auto-Correct + malicious AI trying to corrupt LEMBAR PENGESAHAN)
    const dirty32Zip = new JSZip();
    dirty32Zip.file("[Content_Types].xml", await tpl32Zip.file("[Content_Types].xml").async("text"));
    dirty32Zip.file("_rels/.rels", await tpl32Zip.file("_rels/.rels").async("text"));
    dirty32Zip.file("word/_rels/document.xml.rels", await tpl32Zip.file("word/_rels/document.xml.rels").async("text"));
    dirty32Zip.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    dirty32Zip.file(
      "word/document.xml",
      [
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>`,
        // Cover (indices 0..2)
        `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>LAPORAN PROYEK AKHIR</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Diajukan sebagai syarat kelulusan Program Sarjana.</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>2026</w:t></w:r></w:p>`,
        // LEMBAR PENGESAHAN sheet (indices 3..8 + tbl 0)
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LEMBAR PENGESAHAN</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>RANCANG BANGUN SISTEM INFORMASI</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>Oleh:</w:t></w:r></w:p>`,
        `<w:tbl><w:tblPr><w:tblBorders><w:top w:val="single" w:sz="4" w:color="999999"/><w:left w:val="single" w:sz="4" w:color="999999"/><w:bottom w:val="single" w:sz="4" w:color="999999"/><w:right w:val="single" w:sz="4" w:color="999999"/><w:insideH w:val="single" w:sz="4" w:color="999999"/><w:insideV w:val="single" w:sz="4" w:color="999999"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Penyelia</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Dosen Pembimbing</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Budi Santoso</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Dr. Ahmad</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
        `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>PROGRAM STUDI TEKNIK INFORMATIKA</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:jc w:val="left"/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>2026</w:t></w:r></w:p>`,
        // Split BAB 1 + PENDAHULUAN + H2/H3 + Data Table + Placeholder Box + LAMPIRAN divider + DAFTAR LAMPIRAN + items
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB I</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>PENDAHULUAN</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1.1 Latar Belakang Masalah Sistem Informasi</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Penelitian ini menganalisis alur operasional secara terperinci untuk merancang solusi perangkat lunak yang andal.</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>1.1.1 Tujuan Khusus Penelitian</w:t></w:r></w:p>`,
        `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Komponen</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Keterangan</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>Basis Data</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>PostgreSQL 16</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
        `<w:tbl><w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>[Sisipkan tangkapan layar arsitektur aplikasi di sini]</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR LAMPIRAN</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Lampiran 1: Surat Tugas Lapangan</w:t></w:r></w:p>`,
        `<w:p><w:r><w:t>Lampiran 2: Logbook Mingguan Proyek</w:t></w:r></w:p>`,
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`,
        `</w:body></w:document>`,
      ].join("")
    );
    const dirty32File = new File([await dirty32Zip.generateAsync({ type: "nodebuffer" })], "dirty-32.docx", {
      type: DOCX_MIME32,
    });
    const dirtyBlocks32 = classifyDocumentBlocks(
      parser.parseFromString(await dirty32Zip.file("word/document.xml").async("text"), "application/xml"),
      new Map(),
      ex32.rule,
      undefined
    );
    const prodiBlockIdx = dirtyBlocks32.findIndex((b) => b.text.includes("PROGRAM STUDI TEKNIK INFORMATIKA"));
    const yearFooterBlockIdx = dirtyBlocks32.findIndex(
      (b, idx) => idx > prodiBlockIdx && b.text.trim() === "2026"
    );
    const maliciousAi32 = {
      source: "ai",
      documentLanguage: "id",
      modelUsed: "gemini-3.7-flash",
      batchesCompleted: 1,
      batchesTotal: 1,
      detectedProperNouns: [],
      documentMap: {
        coverRange: [0, 2],
        frontMatterRange: [3, yearFooterBlockIdx],
        chapterIndices: [],
      },
      paragraphDecisions: [
        {
          index: prodiBlockIdx,
          role: "caption_table",
          alignment: "left",
          italicTerms: [],
          excludeTerms: [],
          textPatches: [],
        },
        {
          index: yearFooterBlockIdx,
          role: "heading1",
          pageBreakBefore: true,
          alignment: "left",
          italicTerms: [],
          excludeTerms: [],
          textPatches: [],
        },
      ],
      roleSuggestions: [],
      editorialWarnings: [],
    };
    const autoRule32 = { ...ex32.rule, autoCorrectStructure: true };
    const fixed32Blob = await autoFixDocx(dirty32File, autoRule32, {
      mode: "ai",
      autoCorrectStructure: true,
      aiAnalysis: maliciousAi32,
    });
    const out32Zip = await JSZip.loadAsync(await fixed32Blob.arrayBuffer());
    const out32Doc = parser.parseFromString(await out32Zip.file("word/document.xml").async("text"), "application/xml");
    const out32Body = out32Doc.getElementsByTagNameNS(W_NS, "body")[0];
    const out32Ps = directChildren(out32Body, "p");
    const out32Tbls = directChildren(out32Body, "tbl");

    // Verify cover Diajukan is NOT forced italic
    const diajukanP = out32Ps.find((p) => getParaText(p).includes("Diajukan sebagai syarat"));
    assert.ok(diajukanP, "Missing cover subtitle");
    for (const r of directChildren(diajukanP, "r")) {
      const it = directChild(directChild(r, "rPr"), "i");
      assert.ok(!it || attrW(it, "val") === "0", "Cover 'Diajukan sebagai syarat...' must NOT force italic when originally non-italic");
    }

    // Verify LEMBAR PENGESAHAN front-matter after spacing = 480 (24pt), NOT 960
    const lembarPengP = out32Ps.find((p) => getParaText(p).trim() === "LEMBAR PENGESAHAN");
    assert.equal(attrW(directChild(directChild(lembarPengP, "pPr"), "spacing"), "after"), "480", "LEMBAR PENGESAHAN must use frontMatterAfterPt=24pt (480 twips), not 960");

    // Verify Oleh: & PROGRAM STUDI ... & 2026 inside LEMBAR PENGESAHAN: centered, bold preserved on PROGRAM STUDI, NEVER Caption or Heading1
    const olehP = out32Ps.find((p) => getParaText(p).trim() === "Oleh:");
    assert.equal(attrW(directChild(directChild(olehP, "pPr"), "jc"), "val"), "center", "'Oleh:' in LEMBAR PENGESAHAN must center");
    const prodi32P = out32Ps.find((p) => getParaText(p).includes("PROGRAM STUDI TEKNIK INFORMATIKA"));
    const prodi32PPr = directChild(prodi32P, "pPr");
    assert.notEqual(attrW(directChild(prodi32PPr, "pStyle"), "val"), "Caption", "PROGRAM STUDI in LEMBAR PENGESAHAN must NEVER become Caption");
    assert.equal(attrW(directChild(prodi32PPr, "jc"), "val"), "center", "PROGRAM STUDI in LEMBAR PENGESAHAN must center");
    assert.ok(directChild(directChild(directChildren(prodi32P, "r")[0], "rPr"), "b"), "PROGRAM STUDI must stay bold");
    const tahun2026Sig = out32Ps.find((p, idx) => idx > 3 && getParaText(p).trim() === "2026");
    assert.notEqual(attrW(directChild(directChild(tahun2026Sig, "pPr"), "pStyle"), "val"), "Heading1", "Trailing 2026 in LEMBAR PENGESAHAN must NEVER become Heading1");
    assert.equal(directChild(directChild(tahun2026Sig, "pPr"), "pageBreakBefore"), null, "Trailing 2026 must NEVER get pageBreakBefore");

    // Verify signature table (Penyelia/Dosen Pembimbing) is completely borderless (val="none" on all 6 sides)
    const sig32Borders = directChild(directChild(out32Tbls[0], "tblPr"), "tblBorders");
    for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
      assert.equal(attrW(directChild(sig32Borders, side), "val"), "none", `Signature table border ${side} must be val="none"`);
    }

    // Verify data table uses template borderColor="000000" (not 999999) and placeholder box has auto fill + unbolded
    const data32Borders = directChild(directChild(out32Tbls[1], "tblPr"), "tblBorders");
    assert.equal(attrW(directChild(data32Borders, "top"), "color"), "000000", "Data table border color must use extracted '000000'");
    const phCell = directChild(directChild(out32Tbls[2], "tr"), "tc");
    const phShd = directChild(directChild(phCell, "tcPr"), "shd");
    assert.equal(attrW(phShd, "fill"), "auto", "Single-cell placeholder box must keep fill='auto' (no header shading)");
    const phR0 = directChild(directChild(phCell, "p"), "r");
    const phBold = directChild(directChild(phR0, "rPr"), "b");
    assert.ok(!phBold || attrW(phBold, "val") === "0", "Single-cell placeholder box must NOT be forced bold");

    // Verify merged BAB 1 + <w:br/> + PENDAHULUAN and capped after <= 480 when H2 before >= 240
    const mergedBabP = out32Ps.find((p) => {
      const t = getParaText(p);
      return t.includes("BAB 1") && t.includes("PENDAHULUAN");
    });
    assert.ok(mergedBabP, "Split BAB 1 + PENDAHULUAN must merge into one Heading1 paragraph");
    assert.equal(out32Ps.filter((p) => getParaText(p).trim() === "PENDAHULUAN").length, 0, "Separate PENDAHULUAN paragraph must be removed after merge");
    assert.ok(mergedBabP.getElementsByTagNameNS(W_NS, "br").length >= 1, "Merged Heading1 must contain <w:br/>");
    const mergedSpAfter = Number(attrW(directChild(directChild(mergedBabP, "pPr"), "spacing"), "after") ?? 0);
    assert.ok(mergedSpAfter <= 480, `Merged split BAB after spacing must cap at <= 480 when H2 before >= 240, got ${mergedSpAfter}`);

    // Verify Heading2/Heading3 manual numbered tabs & hanging indent (1.5cm -> ~850/851 twips)
    for (const [subNeedle, expectedSecNum] of [
      ["Latar Belakang", "1.1"],
      ["Tujuan Khusus", "1.1.1"],
    ]) {
      const subP = out32Ps.find((p) => getParaText(p).includes(subNeedle));
      assert.ok(subP, `Missing ${expectedSecNum}`);
      const subPPr = directChild(subP, "pPr");
      const subInd = directChild(subPPr, "ind");
      const hangTw = Number(attrW(subInd, "hanging") ?? 0);
      assert.ok(Math.abs(hangTw - 851) <= 2, `${expectedSecNum} hanging indent must be ~851 (1.5cm), got ${hangTw}`);
      assert.equal(attrW(subInd, "left"), String(hangTw), `${expectedSecNum} left indent must equal hanging`);
      const tabPos = Number(attrW(directChild(directChild(subPPr, "tabs"), "tab"), "pos") ?? 0);
      assert.equal(tabPos, hangTw, `${expectedSecNum} tab stop must match hanging indent`);
      assert.ok(subP.getElementsByTagNameNS(W_NS, "tab").length >= 1, `${expectedSecNum} must separate number via real <w:tab/>`);
    }

    // Verify standalone LAMPIRAN divider + DAFTAR LAMPIRAN pageBreakBefore + Lampiran entries 1.5x/after=80
    const lampDivP = out32Ps.find((p) => getParaText(p).trim() === "LAMPIRAN");
    const daftarLampP = out32Ps.find((p) => getParaText(p).trim() === "DAFTAR LAMPIRAN");
    const lampItem1P = out32Ps.find((p) => getParaText(p).includes("Lampiran 1:"));
    assert.equal(directChild(directChild(lampDivP, "pPr"), "keepNext"), null, "Standalone LAMPIRAN divider before DAFTAR LAMPIRAN must omit keepNext");
    assert.ok(directChild(directChild(daftarLampP, "pPr"), "pageBreakBefore"), "DAFTAR LAMPIRAN after standalone LAMPIRAN must receive pageBreakBefore");
    const lamp1Sp = directChild(directChild(lampItem1P, "pPr"), "spacing");
    assert.equal(attrW(lamp1Sp, "line"), "360", "DAFTAR LAMPIRAN items must receive 1.5x (360) line spacing");
    assert.equal(attrW(lamp1Sp, "after"), "80", "DAFTAR LAMPIRAN items must receive 4pt (80) after spacing");

    // 32c. Part B checks: globals.css, DocxPreview.tsx, docxPagination.ts, and multi-line <br> TOC splitting
    const globalsCss = fs.readFileSync(path.join(PROJECT_ROOT, "src/app/globals.css"), "utf8");
    assert.ok(globalsCss.includes(".docx-preview-canvas .docx-wrapper img"), "globals.css must scope img rules under .docx-preview-canvas .docx-wrapper");
    assert.ok(globalsCss.includes("display: inline-block !important"), "globals.css must restore display: inline-block on preview images");
    assert.ok(globalsCss.includes("border-collapse: collapse"), "globals.css must preserve border-collapse on tables");

    const previewTsx = fs.readFileSync(path.join(PROJECT_ROOT, "src/components/DocxPreview.tsx"), "utf8");
    assert.equal(previewTsx.includes("h-0 overflow-hidden"), false, "DocxPreview must NOT hide loading wrapper inside h-0 overflow-hidden");

    assert.equal(
      shouldForcePageBreakBeforeHeading({
        textNorm: "DAFTAR TABEL",
        isTocOrLink: false,
        inFrontMatterSection: true,
        inTocZone: true,
        isHeadingOrBold: true,
        explicitBreakBefore: true,
      }),
      true,
      "DAFTAR TABEL after DAFTAR ISI must preserve pageBreakBefore even when inTocZone is true"
    );

    // Check extractDocxPaginationPlan preserves pageBreakBefore on DAFTAR TABEL / DAFTAR GAMBAR in Section 1
    const tocBreakZip = new JSZip();
    tocBreakZip.file("[Content_Types].xml", await tpl32Zip.file("[Content_Types].xml").async("text"));
    tocBreakZip.file("_rels/.rels", await tpl32Zip.file("_rels/.rels").async("text"));
    tocBreakZip.file("word/_rels/document.xml.rels", await tpl32Zip.file("word/_rels/document.xml.rels").async("text"));
    tocBreakZip.file(
      "word/document.xml",
      [
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr><w:r><w:t xml:space="preserve">BAB 1 PENDAHULUAN\t1</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/></w:pPr><w:r><w:t>DAFTAR TABEL</w:t></w:r></w:p>`,
        `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:pageBreakBefore/></w:pPr><w:r><w:t>DAFTAR GAMBAR</w:t></w:r></w:p>`,
        `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`,
        `</w:body></w:document>`,
      ].join("")
    );
    const tocPlan = await extractDocxPaginationPlan(
      new Blob([await tocBreakZip.generateAsync({ type: "nodebuffer" })], { type: DOCX_MIME32 })
    );
    const dtAnchor = tocPlan.paragraphAnchors.find((a) => a.textNorm === "DAFTAR TABEL");
    const dgAnchor = tocPlan.paragraphAnchors.find((a) => a.textNorm === "DAFTAR GAMBAR");
    assert.equal(dtAnchor?.pageBreakBefore, true, "extractDocxPaginationPlan must keep pageBreakBefore on DAFTAR TABEL");
    assert.equal(dgAnchor?.pageBreakBefore, true, "extractDocxPaginationPlan must keep pageBreakBefore on DAFTAR GAMBAR");

    // Multi-line <br> TOC splitting & flattening test using lightweight HTML-compatible mock DOM
    const makeMockHtmlDoc = () => {
      const makeNode = (tag) => {
        const attrs = new Map();
        const styleObj = {};
        const node = {
          nodeType: 1,
          tagName: tag.toUpperCase(),
          localName: tag.toLowerCase(),
          childNodes: [],
          parentElement: null,
          parentNode: null,
          style: styleObj,
          get children() {
            return node.childNodes.filter((c) => c.nodeType === 1);
          },
          get childElementCount() {
            return node.children.length;
          },
          get textContent() {
            return node.childNodes.map((c) => c.textContent ?? "").join("");
          },
          set textContent(v) {
            node.childNodes = [];
            if (v) node.appendChild(makeText(v));
          },
          getAttribute(k) {
            return attrs.has(k) ? attrs.get(k) : null;
          },
          setAttribute(k, v) {
            attrs.set(k, String(v));
          },
          appendChild(ch) {
            if (ch.nodeType === 11) {
              for (const fc of [...ch.childNodes]) node.appendChild(fc);
              return ch;
            }
            if (ch.parentNode && ch.parentNode.childNodes) {
              const idx = ch.parentNode.childNodes.indexOf(ch);
              if (idx !== -1) ch.parentNode.childNodes.splice(idx, 1);
            }
            ch.parentNode = node;
            ch.parentElement = node.tagName ? node : null;
            node.childNodes.push(ch);
            return ch;
          },
          append(...items) {
            for (const it of items) node.appendChild(it);
          },
          cloneNode(deep = false) {
            const c = makeNode(node.tagName);
            for (const [k, v] of attrs) c.setAttribute(k, v);
            Object.assign(c.style, node.style);
            if (deep) {
              for (const ch of node.childNodes) c.appendChild(ch.cloneNode(true));
            }
            return c;
          },
          closest(sel) {
            const tags = new Set(sel.split(",").map((s) => s.trim().toUpperCase()));
            let cur = node;
            while (cur) {
              if (tags.has(cur.tagName)) return cur;
              cur = cur.parentElement;
            }
            return null;
          },
          querySelector(sel) {
            return node.querySelectorAll(sel)[0] ?? null;
          },
          querySelectorAll(sel) {
            const res = [];
            const walk = (root) => {
              for (const ch of root.children) {
                const matchSpan = sel === "span" && ch.tagName === "SPAN";
                const matchBr = sel === "br" && ch.tagName === "BR";
                const matchLeader = sel === "[data-docx-tab-leader]" && ch.getAttribute("data-docx-tab-leader") !== null;
                const matchArtP = sel === "article p" && ch.tagName === "P" && ch.closest("article") !== null;
                if (matchSpan || matchBr || matchLeader || matchArtP) res.push(ch);
                walk(ch);
              }
            };
            walk(node);
            return res;
          },
        };
        return node;
      };
      const makeText = (txt) => ({
        nodeType: 3,
        textContent: txt,
        parentNode: null,
        parentElement: null,
        cloneNode: () => makeText(txt),
      });
      const mockDoc = {
        createElement: (t) => makeNode(t),
        createDocumentFragment: () => ({
          nodeType: 11,
          childNodes: [],
          appendChild(ch) {
            this.childNodes.push(ch);
            return ch;
          },
        }),
        createTextNode: makeText,
      };
      const wrapper = makeNode("div");
      const article = makeNode("article");
      const tocP = makeNode("p");
      for (const [label, pg, isLast] of [
        ["Tabel 1.1 Data Pertama", "1", false],
        ["Tabel 1.2 Data Kedua", "2", false],
        ["Tabel 1.3 Data Ketiga", "3", true],
      ]) {
        const sTxt = makeNode("span");
        sTxt.appendChild(makeText(label));
        const sTab = makeNode("span");
        sTab.appendChild(makeText("\u2003"));
        const sPg = makeNode("span");
        sPg.appendChild(makeText(pg));
        tocP.append(sTxt, sTab, sPg);
        if (!isLast) tocP.appendChild(makeNode("br"));
      }
      article.appendChild(tocP);
      wrapper.appendChild(article);
      wrapper.ownerDocument = mockDoc;
      return { wrapper, article, tocP };
    };
    const { wrapper: mWrap, article: mArt, tocP: mTocP } = makeMockHtmlDoc();
    applyResolvedTocTabStops(mWrap, {
      sections: [],
      paragraphAnchors: [],
      tocTabs: [
        {
          textNorm: "Tabel 1.1 Data Pertama 1Tabel 1.2 Data Kedua 2Tabel 1.3 Data Ketiga 3",
          posPt: 400,
          align: "right",
          leader: "dot",
        },
      ],
    });
    const tocLineDivs = mTocP.children.filter((c) => c.getAttribute("data-docx-toc-line") === "true");
    assert.equal(tocLineDivs.length, 3, "Multi-line <br> TOC paragraph must split into 3 data-docx-toc-line divs");
    for (const d of tocLineDivs) {
      assert.ok(d.querySelector("[data-docx-tab-leader]") !== null, "Each split TOC line must receive its own dot leader");
      assert.equal(isDomElementTocLike(d, d.textContent), true, "Each split TOC line must classify as TOC element");
    }
    const flatBlocks = extractFlattenedArticleBlocks(mArt);
    assert.equal(flatBlocks.length, 3, "extractFlattenedArticleBlocks must flatten 3 data-docx-toc-line rows for pagination");
  }

  console.log("Test 33: Free-tier pass2-audit 503 optimization, cooled 3.7-flash skip & all-cooled ordering...");
  {
    const prevFetch = globalThis.fetch;
    const prevAbortTimeout = AbortSignal.timeout;
    const prevKeys = process.env.GEMINI_API_KEYS;
    const prevKey = process.env.GEMINI_API_KEY;
    const prevBatchModel = process.env.GEMINI_BATCH_MODEL;
    const prevStructModel = process.env.GEMINI_STRUCTURAL_MODEL;
    const origWarn = console.warn;
    console.warn = () => {};

    try {
      delete process.env.GEMINI_BATCH_MODEL;
      delete process.env.GEMINI_STRUCTURAL_MODEL;

      // 33a. orderModelsWithCooldown puts -lite first when ALL models are in cooldown; pass1-map & verify-fix try -lite first
      modelCooldownUntil.clear();
      markModelCooldown(modelCooldownUntil, "gemini-3.7-flash");
      markModelCooldown(modelCooldownUntil, "gemini-3.5-flash-lite");
      const allCooled = orderModelsWithCooldown(modelCooldownUntil, [
        "gemini-3.7-flash",
        "gemini-3.5-flash-lite",
      ]);
      assert.deepEqual(
        allCooled.ordered,
        ["gemini-3.5-flash-lite", "gemini-3.7-flash"],
        "When all models are cooled, -lite must be sorted first"
      );

      process.env.GEMINI_API_KEYS = "test-33a-key1,test-33a-key2";
      delete process.env.GEMINI_API_KEY;
      for (const [mIdx, testMode] of ["pass1-map", "verify-fix"].entries()) {
        modelCooldownUntil.clear();
        markModelCooldown(modelCooldownUntil, "gemini-3.7-flash");
        markModelCooldown(modelCooldownUntil, "gemini-3.5-flash-lite");
        const seenModels = [];
        globalThis.fetch = async (url) => {
          seenModels.push(String(url));
          const payload =
            testMode === "pass1-map"
              ? { documentLanguage: "id", structuralDecisions: [], headingGroups: [] }
              : { verifiedFixes: [], paragraphDecisions: [] };
          return new Response(
            JSON.stringify({
              candidates: [{ content: { parts: [{ text: JSON.stringify(payload) }] } }],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };
        const resCooled = await aiAnalyzePost(
          new Request("http://127.0.0.1/api/ai-analyze", {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              "x-forwarded-for": `127.0.33.${10 + mIdx}`,
            },
            body: JSON.stringify({
              mode: testMode,
              tier: "free",
              paragraphs: [{ index: 0, text: "Paragraf uji cooldown.", localRole: "body" }],
            }),
          })
        );
        assert.equal(resCooled.status, 200, `${testMode} must succeed cleanly when all models cooled`);
        assert.ok(
          seenModels[0]?.includes("gemini-3.5-flash-lite"),
          `${testMode} must call gemini-3.5-flash-lite first when both models are cooled, got ${seenModels[0]}`
        );
      }

      // 33b. Free-tier pass2-audit skips cooled gemini-3.7-flash completely & runs 2 quick backoff retries on -lite rotating keys
      for (const [aliasIdx, modeAlias] of ["pass2-audit", "pass2"].entries()) {
        modelCooldownUntil.clear();
        markModelCooldown(modelCooldownUntil, "gemini-3.7-flash");
        process.env.GEMINI_API_KEYS = "test-33b-k1,test-33b-k2,test-33b-k3";
        delete process.env.GEMINI_API_KEY;
        const calls = [];
        const usedKeys = [];
        globalThis.fetch = async (url, init) => {
          const urlStr = String(url);
          calls.push(urlStr);
          const hdrs = init?.headers;
          const headerKey =
            hdrs instanceof Headers
              ? hdrs.get("x-goog-api-key")
              : hdrs?.["x-goog-api-key"] ?? hdrs?.["X-Goog-Api-Key"];
          const urlKey = new URL(urlStr).searchParams.get("key");
          usedKeys.push(headerKey || urlKey || "");
          if (calls.length <= 2) {
            return new Response(
              JSON.stringify({ error: { status: "UNAVAILABLE", message: "Service unavailable" } }),
              { status: 503 }
            );
          }
          return new Response(
            JSON.stringify({
              candidates: [
                {
                  content: {
                    parts: [
                      {
                        text: JSON.stringify({
                          documentLanguage: "id",
                          detectedProperNouns: [],
                          paragraphDecisions: [],
                          editorialWarnings: [],
                        }),
                      },
                    ],
                  },
                },
              ],
            }),
            { status: 200, headers: { "Content-Type": "application/json" } }
          );
        };
        const t0 = Date.now();
        const resSkip = await aiAnalyzePost(
          new Request("http://127.0.0.1/api/ai-analyze", {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              "x-forwarded-for": `127.0.33.${20 + aliasIdx}`,
            },
            body: JSON.stringify({
              mode: modeAlias,
              tier: "free",
              paragraphs: [{ index: 0, text: "Paragraf uji skip 3.7-flash.", localRole: "body" }],
            }),
          })
        );
        const elapsedMs = Date.now() - t0;
        assert.equal(resSkip.status, 200, `${modeAlias} must recover on 2nd lite backoff retry`);
        assert.equal(calls.length, 3, `${modeAlias} must make 3 calls (initial + 2 lite retries)`);
        assert.ok(
          calls.every((u) => u.includes("gemini-3.5-flash-lite") && !u.includes("gemini-3.7-flash")),
          `${modeAlias} must skip cooled gemini-3.7-flash completely, calls=${JSON.stringify(calls)}`
        );
        assert.equal(new Set(usedKeys.filter(Boolean)).size, 3, "Each -lite 503 retry must rotate to next API key");
        assert.ok(elapsedMs >= 3300, `Expected 1200+2500ms backoff before 3rd attempt, took ${elapsedMs}ms`);
      }

      // 33c. Free-tier pass2-audit caps healthy 3.7-flash at 12_000ms and recovers via -lite retry if 3.7-flash times out (504)
      modelCooldownUntil.clear();
      process.env.GEMINI_API_KEYS = "test-33c-k1,test-33c-k2";
      delete process.env.GEMINI_API_KEY;
      const recordedTimeouts33c = [];
      AbortSignal.timeout = (ms) => {
        recordedTimeouts33c.push(ms);
        return prevAbortTimeout.call(AbortSignal, ms);
      };
      const calls33c = [];
      globalThis.fetch = async (url) => {
        const u = String(url);
        calls33c.push(u);
        if (u.includes("gemini-3.5-flash-lite") && calls33c.length === 1) {
          return new Response(
            JSON.stringify({ error: { status: "UNAVAILABLE", message: "Lite spike 503" } }),
            { status: 503 }
          );
        }
        if (u.includes("gemini-3.7-flash")) {
          const timeoutErr = new Error("Aborted due to timeout");
          timeoutErr.name = "TimeoutError";
          throw timeoutErr;
        }
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        documentLanguage: "id",
                        detectedProperNouns: [],
                        paragraphDecisions: [],
                        editorialWarnings: [],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };
      const t33c = Date.now();
      const res33c = await aiAnalyzePost(
        new Request("http://127.0.0.1/api/ai-analyze", {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            "x-forwarded-for": "127.0.33.30",
          },
          body: JSON.stringify({
            mode: "pass2-audit",
            tier: "free",
            paragraphs: [{ index: 0, text: "Paragraf uji timeout 3.7-flash.", localRole: "body" }],
          }),
        })
      );
      const elapsed33c = Date.now() - t33c;
      assert.equal(res33c.status, 200, "Must recover via -lite retry after 503 on lite + 504 timeout on 3.7-flash");
      assert.equal(calls33c.length, 3, "Must attempt lite -> 3.7-flash (timeout) -> lite recovery");
      assert.equal(recordedTimeouts33c[1], 12_000, `Healthy 3.7-flash timeout on free pass2-audit must be 12_000ms, got ${recordedTimeouts33c[1]}`);
      assert.ok((modelCooldownUntil.get("gemini-3.7-flash") ?? 0) > Date.now(), "Timed-out 3.7-flash must be placed in cooldown");
      assert.ok(elapsed33c >= 1350, `Expected post-loop -lite recovery backoff, took ${elapsed33c}ms`);
    } finally {
      console.warn = origWarn;
      globalThis.fetch = prevFetch;
      AbortSignal.timeout = prevAbortTimeout;
      if (prevKeys === undefined) delete process.env.GEMINI_API_KEYS;
      else process.env.GEMINI_API_KEYS = prevKeys;
      if (prevKey === undefined) delete process.env.GEMINI_API_KEY;
      else process.env.GEMINI_API_KEY = prevKey;
      if (prevBatchModel === undefined) delete process.env.GEMINI_BATCH_MODEL;
      else process.env.GEMINI_BATCH_MODEL = prevBatchModel;
      if (prevStructModel === undefined) delete process.env.GEMINI_STRUCTURAL_MODEL;
      else process.env.GEMINI_STRUCTURAL_MODEL = prevStructModel;
      modelCooldownUntil.clear();
    }
  }

  console.log("Test 34: Post-fix auditDocx hanging-indent headings, <w:br/> BAB case & shifted paragraph AI index lookup...");
  {
    const parser = new DOMParser();
    const baseSkripsi = FORMAT_PRESETS.find((p) => p.id === "skripsi-4433");
    assert.ok(baseSkripsi, "skripsi-4433 preset must exist");
    const kpTemplateRule = {
      ...baseSkripsi,
      id: "custom-template-test-34",
      name: "Template KP Test 34",
      badge: "Dari Template",
      autoCorrectStructure: true,
      italicizeForeignTerms: true,
      headings: {
        ...baseSkripsi.headings,
        h1Uppercase: true,
        h1Center: true,
        h1Bold: true,
        h2HangingCm: 1.5,
        h3HangingCm: 1.5,
        indentSubheadings: false,
        chapterNumbering: "arabic",
      },
    };

    const origParasXml = [
      // 0: Cover title
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>LAPORAN KERJA PRAKTIK</w:t></w:r></w:p>`,
      // 1: Cover subtitle
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>SKRIPSI</w:t></w:r></w:p>`,
      // 2..4: Excess empty paragraphs that autoFixDocx deletes (shifts downstream indices)
      `<w:p/>`,
      `<w:p/>`,
      `<w:p/>`,
      // 5: DAFTAR ISI
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>DAFTAR ISI</w:t></w:r></w:p>`,
      // 6: TOC line
      `<w:p><w:r><w:t>BAB 1 PENDAHULUAN ................................................ 1</w:t></w:r></w:p>`,
      // 7..8: Excess empty paragraphs deleted before BAB 1
      `<w:p/>`,
      `<w:p/>`,
      // 9..10: Split BAB 1 + PENDAHULUAN (autoFixDocx merges into 1 para with <w:br/> -> shifts indices further!)
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB 1</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>pendahuluan</w:t></w:r></w:p>`,
      // 11: H2 with manual section number (will receive left=851 hanging=851 without numPr)
      `<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1.1 Latar Belakang</w:t></w:r></w:p>`,
      // 12: H3 with manual section number (will receive left=851 hanging=851 without numPr)
      `<w:p><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>1.1.1 Tujuan Proyek</w:t></w:r></w:p>`,
      // 13: Body A (contains deployment & microservice; index 13 pre-fix -> shifts significantly post-fix!)
      `<w:p><w:r><w:t>Pengembangan sistem monitoring backend mengadopsi pipeline deployment modern berbasis container dalam proyek kerja praktik ini.</w:t></w:r></w:p>`,
      // 14: Body B (contains 'sistem', and post-fix shift places Body B at an index that held an earlier paragraph pre-fix!)
      `<w:p><w:r><w:t>Implementasi arsitektur microservice dan testing otomatis memastikan modul API berjalan stabil bagi pengguna.</w:t></w:r></w:p>`,
      // 15: Body C (has excludeTerms: ['framework'] on 'FrameworkNusa' Indonesian brand + typo patch)
      `<w:p><w:r><w:t>Penerapan standar keamanan menggunakan FrameworkNusa untuk mengelola datbase internal perusahaan secara terpadu.</w:t></w:r></w:p>`,
    ];

    const z34 = new JSZip();
    z34.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    z34.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    z34.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:line="360" w:lineRule="auto"/><w:jc w:val="left"/></w:pPr><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    z34.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${origParasXml.join("")}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`
    );

    const file34 = new File([await z34.generateAsync({ type: "nodebuffer" })], "kp-test-34.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });

    // Build mock aiAnalysis WITH sourceText (as produced by analyzeDocumentWithAi)
    const aiWithSourceText = {
      source: "ai",
      modelUsed: "gemini-3.5-flash-lite",
      documentLanguage: "id",
      detectedProperNouns: ["FrameworkNusa"],
      bab1StartIndex: 9,
      paragraphDecisions: [
        {
          index: 13,
          sourceText: "Pengembangan sistem monitoring backend mengadopsi pipeline deployment modern berbasis container dalam proyek kerja praktik ini.",
          role: "body",
          italicTerms: ["monitoring", "backend", "pipeline", "deployment", "container"],
        },
        {
          index: 14,
          sourceText: "Implementasi arsitektur microservice dan testing otomatis memastikan modul API berjalan stabil bagi pengguna.",
          role: "body",
          italicTerms: ["microservice", "testing"],
          excludeTerms: ["API"],
        },
        {
          index: 15,
          sourceText: "Penerapan standar keamanan menggunakan FrameworkNusa untuk mengelola datbase internal perusahaan secara terpadu.",
          role: "body",
          italicTerms: [],
          excludeTerms: ["FrameworkNusa"],
          textPatches: [{ find: "datbase", replace: "database", reason: "Typo database" }],
        },
      ],
      roleSuggestions: [],
      editorialWarnings: [],
    };

    const fixed34Blob = await autoFixDocx(file34, kpTemplateRule, {
      mode: "ai",
      autoCorrectStructure: true,
      aiAnalysis: aiWithSourceText,
    });
    const fixed34File = new File([await fixed34Blob.arrayBuffer()], "kp-test-34_rapi.docx", {
      type: fixed34Blob.type,
    });

    // Verify XML produced: excess empty lines removed, BAB 1 + PENDAHULUAN merged with <w:br/>, H2/H3 have hanging=851 left=851 without numPr
    const fixed34Doc = parser.parseFromString(
      await (await JSZip.loadAsync(await fixed34Blob.arrayBuffer())).file("word/document.xml").async("text"),
      "application/xml"
    );
    const fixed34Paras = directChildren(fixed34Doc.getElementsByTagNameNS(W_NS, "body")[0], "p");
    assert.ok(
      fixed34Paras.length < origParasXml.length,
      `Expected post-fix paragraph count (${fixed34Paras.length}) < original (${origParasXml.length})`
    );
    const h2FixedEl = fixed34Paras.find((p) => getParaText(p).includes("Latar Belakang"));
    assert.ok(h2FixedEl, "Expected 1.1 Latar Belakang paragraph");
    const h2IndFixed = directChild(directChild(h2FixedEl, "pPr"), "ind");
    assert.equal(attrW(h2IndFixed, "left"), "850", "H2 must apply left=850 (1.5cm)");
    assert.equal(attrW(h2IndFixed, "hanging"), "850", "H2 must apply hanging=850 (1.5cm)");

    // 34a & 34b (with sourceText + typo patch + shifted index): post-fix score MUST reach 100% (10/10)!
    const audit34WithSource = await auditDocx(fixed34File, kpTemplateRule, {
      mode: "ai",
      aiAnalysis: aiWithSourceText,
    });
    assert.equal(
      audit34WithSource.issues.some((i) => i.id === "headings"),
      false,
      `auditDocx must pass hanging-indent H2/H3 & merged BAB 1 case check; issues=${JSON.stringify(audit34WithSource.issues)}`
    );
    assert.equal(
      audit34WithSource.issues.some((i) => i.id === "foreign-italic"),
      false,
      `auditDocx must pass foreign-italic when paragraph indices shifted & text patched; issues=${JSON.stringify(audit34WithSource.issues)}`
    );
    assert.equal(
      audit34WithSource.score,
      100,
      `Post-fix score with sourceText AI decisions must be 100% (10/10), got ${audit34WithSource.score}% (${audit34WithSource.passedChecks}/${audit34WithSource.totalChecks}); issues=${JSON.stringify(audit34WithSource.issues)}`
    );

    // 34c (WITHOUT sourceText — shifted raw post-fix index collides with another paragraph's italicTerms!):
    // Find post-fix index of Body A ('Pengembangan sistem monitoring...') and attach an UNRELATED decision (kubernetes/swagger) at THAT shifted index!
    const shiftedIndexOfBodyA = fixed34Paras.findIndex((p) =>
      getParaText(p).includes("Pengembangan sistem monitoring backend")
    );
    assert.ok(shiftedIndexOfBodyA >= 0 && shiftedIndexOfBodyA !== 13, "Body A index must have shifted post-fix");
    const aiWithoutSourceTextShifted = {
      source: "ai",
      modelUsed: "gemini-3.5-flash-lite",
      documentLanguage: "id",
      detectedProperNouns: ["FrameworkNusa"],
      bab1StartIndex: 9,
      paragraphDecisions: [
        // Deliberately placed at the shifted index where Body A now sits post-fix, belonging to another paragraph!
        {
          index: shiftedIndexOfBodyA,
          role: "body",
          italicTerms: ["sistem", "modul", "k8s-unrelated"],
        },
        // Unshifted pre-fix index (13) without sourceText
        {
          index: 13,
          role: "body",
          italicTerms: ["monitoring", "backend", "pipeline", "deployment", "container"],
        },
      ],
      roleSuggestions: [],
      editorialWarnings: [],
    };
    const audit34ShiftedLegacy = await auditDocx(fixed34File, kpTemplateRule, {
      mode: "ai",
      aiAnalysis: aiWithoutSourceTextShifted,
    });
    assert.equal(
      audit34ShiftedLegacy.issues.some((i) => i.id === "foreign-italic"),
      false,
      `auditDocx must reject mismatched shifted index decision & not inject 'sistem'/'modul' as false foreign-italic; issues=${JSON.stringify(audit34ShiftedLegacy.issues)}`
    );
    assert.equal(
      audit34ShiftedLegacy.score,
      100,
      `Post-fix score with shifted index collision must still reach 100% (10/10), got ${audit34ShiftedLegacy.score}%; issues=${JSON.stringify(audit34ShiftedLegacy.issues)}`
    );

    // 34d. Verify AI status pill wrapping classes in page.tsx & AuditResultCard.tsx
    const pageTsxSrc = fs.readFileSync(path.join(PROJECT_ROOT, "src/app/page.tsx"), "utf8");
    const cardTsxSrc = fs.readFileSync(path.join(PROJECT_ROOT, "src/components/AuditResultCard.tsx"), "utf8");
    assert.ok(
      pageTsxSrc.includes("max-w-full flex-1 flex-wrap items-center break-words"),
      "page.tsx AI status pill must include max-w-full flex-wrap break-words wrapping classes"
    );
    assert.ok(
      cardTsxSrc.includes("min-w-0 max-w-full flex-wrap items-center break-words"),
      "AuditResultCard.tsx AI status pill must include max-w-full flex-wrap break-words wrapping classes"
    );
  }

  console.log("Test 35: KP table borders, LEMBAR PENGESAHAN Name+NIM signature protection & LAMPIRAN N spacing...");
  {
    const parser = new DOMParser();
    const baseSkripsi = FORMAT_PRESETS.find((p) => p.id === "skripsi-4433");
    assert.ok(baseSkripsi, "skripsi-4433 preset must exist");
    const kp35Rule = {
      ...baseSkripsi,
      id: "custom-template-test-35",
      name: "Template KP Test 35",
      badge: "Dari Template",
      autoCorrectStructure: true,
      marginsCm: { top: 3, left: 4, right: 3, bottom: 3 },
      table: {
        ...baseSkripsi.table,
        fontSizePt: 11,
        borderColor: "000000",
      },
      headings: {
        ...baseSkripsi.headings,
        h1Pt: 14,
        h1AfterPt: 48,
        frontMatterAfterPt: 24,
        chapterNumbering: "arabic",
      },
    };

    const makeTableXml = (rowsData) =>
      `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>` +
      rowsData
        .map(
          (row) =>
            `<w:tr>${row
              .map(
                (cellTxt) =>
                  `<w:tc><w:p><w:r><w:t>${cellTxt}</w:t></w:r></w:p></w:tc>`
              )
              .join("")}</w:tr>`
        )
        .join("") +
      `</w:tbl>`;

    // 1. 6x4 table containing 'diperiksa' (Tabel 4.2) and 7x4 table containing 'Paraf Penyelia' (Lampiran 4)
    const tblParam6x4 = makeTableXml([
      ["Parameter Operasional", "Standar", "Status", "Keterangan"],
      ["Kecepatan Potong", "1200 mm/m", "Diperiksa", "Stabil"],
      ["Daya Laser", "80%", "Sesuai", "Optimal"],
      ["Tekanan Udara", "0.6 MPa", "Sesuai", "Normal"],
      ["Suhu Chiller", "22 C", "Sesuai", "Baik"],
      ["Ketebalan Plat", "3 mm", "Sesuai", "Lulus"],
    ]);
    const tblLogbook7x4 = makeTableXml([
      ["Periode", "Kegiatan", "Catatan", "Paraf Penyelia"],
      ["Minggu 1", "Observasi mesin", "Baik", "OK"],
      ["Minggu 2", "Analisis alur kerja", "Lanjut", "OK"],
      ["Minggu 3", "Desain basis data", "Disetujui", "OK"],
      ["Minggu 4", "Implementasi API", "Bagus", "OK"],
      ["Minggu 5", "Pengujian modul", "Selesai", "OK"],
      ["Minggu 6", "Finalisasi laporan", "Siap", "OK"],
    ]);
    const tblSig1x2 = makeTableXml([
      ["Menyetujui, Penyelia", "Mengetahui, Dosen Pembimbing"],
    ]);

    const doc35Xml = [
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>`,
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>LAPORAN KERJA PRAKTIK</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>SKRIPSI</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr><w:r><w:t>LEMBAR PENGESAHAN</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>PENGEMBANGAN SISTEM INFORMASI MONITORING PRODUKSI</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8500"/></w:tabs><w:jc w:val="left"/></w:pPr><w:r><w:t>Oleh:</w:t><w:br/><w:t>M. Fadil Anhar</w:t><w:tab/><w:t>2428240158</w:t></w:r></w:p>`,
      tblSig1x2,
      `<w:p><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>PROGRAM STUDI SISTEM INFORMASI</w:t><w:br/><w:t>FAKULTAS SAINS DAN TEKNOLOGI</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>KATA PENGANTAR</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>Paragraf pembuka berisi ucapan terima kasih kepada seluruh pihak yang mendukung penyusunan laporan kerja praktik ini. NIM penulis pada arsip tercatat 2428240158&#x9;2428240158</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>Paragraf pendahuluan menguraikan latar belakang dan rumusan masalah operasional perusahaan.</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:t>Tabel 4.2 Parameter Operasional</w:t></w:r></w:p>`,
      tblParam6x4,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN 3</w:t><w:br/><w:t>TRANSKRIP WAWANCARA DENGAN PENYELIA</w:t></w:r></w:p>`,
      `<w:p><w:r><w:t>Berikut ringkasan transkrip wawancara bersama pihak penyelia di lokasi kerja praktik.</w:t></w:r></w:p>`,
      `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>LAMPIRAN 4</w:t><w:br/><w:t>CATATAN KEGIATAN LOGBOOK</w:t></w:r></w:p>`,
      tblLogbook7x4,
      `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1701" w:right="1701" w:bottom="1701" w:left="2268"/></w:sectPr>`,
      `</w:body></w:document>`,
    ].join("");

    const z35 = new JSZip();
    z35.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    z35.file(
      "_rels/.rels",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );
    z35.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    z35.file("word/document.xml", doc35Xml);

    // Direct helper unit assertions
    const parsed35In = parser.parseFromString(doc35Xml, "application/xml");
    const body35In = parsed35In.getElementsByTagNameNS(W_NS, "body")[0];
    const inTbls = directChildren(body35In, "tbl");
    assert.equal(inTbls.length, 3, "Expected 3 tables in fixture");
    assert.equal(isSignatureOrApprovalTable(inTbls[0], "LEMBAR PENGESAHAN"), true, "1x2 signature table must be true");
    assert.equal(isSignatureOrApprovalTable(inTbls[1], "LEMBAR PENGESAHAN"), false, "6x4 data table with 'diperiksa' must NOT be misclassified even with LEMBAR PENGESAHAN context");
    assert.equal(isSignatureOrApprovalTable(inTbls[2], "LAMPIRAN 4"), false, "7x4 table with 'Paraf Penyelia' must return false");

    // Classifier assertion: Oleh:\nM. Fadil Anhar\t2428240158 inside LEMBAR PENGESAHAN stays 'signature', NEVER 'toc-entry'/'toc'
    const styles35Doc = parser.parseFromString(await z35.file("word/styles.xml").async("text"), "application/xml");
    const style35Ctx = parseStylesContext(styles35Doc, null);
    const body35Elements = Array.from(body35In.childNodes).filter((n) => n.nodeType === 1);
    const classified35 = classifyDocumentBlocks(body35Elements, kp35Rule, style35Ctx, new Set(), null);
    const olehClassified = classified35.find((b) => b.text.includes("M. Fadil Anhar"));
    assert.ok(olehClassified, "Oleh paragraph must be classified");
    assert.equal(olehClassified.role, "signature", `Oleh + NIM paragraph inside LEMBAR PENGESAHAN must be 'signature', got '${olehClassified.role}'`);
    assert.equal(
      classified35.some((b) => b.role === "toc-entry" || b.role === "toc"),
      false,
      "NIM tab inside front matter must NOT be classified as toc/toc-entry"
    );

    // Run autoFixDocx and verify OOXML outputs
    const file35 = new File([await z35.generateAsync({ type: "nodebuffer" })], "kp-test-35.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const fixed35Blob = await autoFixDocx(file35, kp35Rule, {
      mode: "standard",
      autoCorrectStructure: true,
    });
    const fixed35Zip = await JSZip.loadAsync(await fixed35Blob.arrayBuffer());
    const fixed35Doc = parser.parseFromString(
      await fixed35Zip.file("word/document.xml").async("text"),
      "application/xml"
    );
    const fixed35Body = fixed35Doc.getElementsByTagNameNS(W_NS, "body")[0];
    const outTbls35 = directChildren(fixed35Body, "tbl");
    assert.equal(outTbls35.length, 3);

    const readTblTopBorder = (tblEl) => {
      const topEl = directChild(directChild(directChild(tblEl, "tblPr"), "tblBorders"), "top");
      return { val: attrW(topEl, "val"), color: attrW(topEl, "color") };
    };
    assert.equal(readTblTopBorder(outTbls35[0]).val, "none", "1x2 approval signature table must remain borderless (val='none')");
    assert.equal(readTblTopBorder(outTbls35[1]).val, "single", "6x4 data table with 'diperiksa' must retain single border");
    assert.equal(readTblTopBorder(outTbls35[1]).color, "000000", "6x4 data table border must be #000000");
    assert.equal(readTblTopBorder(outTbls35[2]).val, "single", "7x4 Lampiran 4 table with 'Paraf Penyelia' must retain single border");
    assert.equal(readTblTopBorder(outTbls35[2]).color, "000000", "7x4 Lampiran 4 table border must be #000000");

    const outParas35 = directChildren(fixed35Body, "p");
    const outOlehP = outParas35.find((p) => getParaText(p).includes("M. Fadil Anhar"));
    assert.ok(outOlehP, "Oleh paragraph must exist in output");
    const outOlehPPr = directChild(outOlehP, "pPr");
    assert.equal(attrW(directChild(outOlehPPr, "jc"), "val"), "center", "Oleh + NIM in LEMBAR PENGESAHAN must be centered");
    const outOlehTabs = directChild(outOlehPPr, "tabs");
    const hasDotTab = outOlehTabs
      ? directChildren(outOlehTabs, "tab").some((t) => attrW(t, "leader") === "dot")
      : false;
    assert.equal(hasDotTab, false, "Oleh + NIM must NOT retain any leader='dot' tab stop");

    const outTitleApproval = outParas35.find((p) => getParaText(p).includes("PENGEMBANGAN SISTEM INFORMASI"));
    assert.ok(outTitleApproval, "Approval ALL-CAPS title must exist");
    assert.equal(attrW(directChild(directChild(outTitleApproval, "pPr"), "jc"), "val"), "center", "Approval title must be centered");
    const titleBold = directChildren(outTitleApproval, "r").some((r) => directChild(directChild(r, "rPr"), "b") !== null);
    assert.equal(titleBold, true, "Approval ALL-CAPS title must receive bold: true");

    const outLamp3 = outParas35.find((p) => getParaText(p).includes("LAMPIRAN 3"));
    assert.ok(outLamp3, "LAMPIRAN 3 heading must exist");
    const lamp3After = attrW(directChild(directChild(outLamp3, "pPr"), "spacing"), "after");
    assert.equal(lamp3After, "480", `LAMPIRAN 3 heading after spacing must be 480 twips (24pt), got ${lamp3After}`);
  }

  // Test 36: Writing Analysis engine (local similarity, AI stylometry & document context selection)
  {
    console.log("Test 36: WritingTools local similarity, AI stylometry & chatbot context selector...");
    const metas36 = [
      {
        paragraphIndex: 0,
        text: "BAB 1 PENDAHULUAN",
        editable: true,
        deletable: false,
        align: "center",
        currentRole: "body",
      },
      {
        paragraphIndex: 1,
        text: "Sistem informasi manajemen inventori dirancang untuk mengurangi kesalahan pencatatan stok gudang pada perusahaan manufaktur.",
        editable: true,
        deletable: true,
        align: "both",
        currentRole: "body",
      },
      {
        paragraphIndex: 2,
        text: "2.1 Tinjauan Pustaka",
        editable: true,
        deletable: false,
        align: "left",
        currentRole: "h2",
      },
      {
        paragraphIndex: 3,
        text: "Sistem informasi manajemen inventori dirancang untuk mengurangi kesalahan pencatatan stok gudang harian secara terstruktur.",
        editable: true,
        deletable: true,
        align: "both",
        currentRole: "body",
      },
      {
        paragraphIndex: 4,
        text: "Daftar Isi ......... 1",
        editable: true,
        deletable: true,
        align: "left",
        currentRole: "body",
      },
      {
        paragraphIndex: 5,
        text: "BAB V KESIMPULAN DAN SARAN",
        editable: true,
        deletable: false,
        align: "center",
        currentRole: "body",
      },
      {
        paragraphIndex: 6,
        text: "Kesimpulannya, implementasi modul pemantauan gudang menekan selisih stok hingga nol koma lima persen per kuartal.",
        editable: true,
        deletable: true,
        align: "both",
        currentRole: "body",
      },
    ];

    const body36 = extractBodyParagraphsForAnalysis(metas36);
    assert.deepEqual(
      body36.map((p) => p.index),
      [1, 3, 6],
      "extractBodyParagraphsForAnalysis must keep only narrative paragraphs and filter h2/headings/TOC"
    );

    const refText =
      "Menurut literatur terdahulu, sistem informasi manajemen inventori dirancang untuk mengurangi kesalahan pencatatan stok gudang harian di pabrik.";
    const simReport = runLocalSimilarityCheck(body36, refText);
    assert.ok(
      simReport.internalDuplicates.length >= 1,
      "Expected internal duplicate between paragraphs 1 and 3"
    );
    assert.ok(
      simReport.internalDuplicates[0].similarity >= 0.28,
      `Expected Jaccard similarity >= 0.28, got ${simReport.internalDuplicates[0].similarity}`
    );
    assert.ok(
      simReport.referenceMatches.length >= 1,
      "Expected reference text overlap match on inventory paragraphs"
    );
    assert.ok(
      simReport.referenceMatches[0].overlapPercent > 0 &&
        simReport.referenceMatches[0].matchedPhrases.length > 0,
      "Expected positive overlapPercent and matched phrases"
    );
    assert.ok(
      simReport.localRiskScore > 0,
      `Expected localRiskScore > 0, got ${simReport.localRiskScore}`
    );

    const aiStylePara = {
      index: 10,
      text: "Dalam era digital yang terus berkembang, sistem informasi manajemen tidak hanya mempercepat administrasi tetapi juga meningkatkan transparansi organisasi secara komprehensif. Lebih lanjut, integrasi basis data memainkan peran krusial dalam mengoptimalkan efisiensi kerja di seluruh divisi perusahaan secara berkelanjutan. Sebagai kesimpulan, penerapan teknologi modern memberikan dampak positif signifikan bagi daya saing bisnis.",
    };
    const humanStylePara = {
      index: 11,
      text: "Saat observasi minggu ketiga di lantai produksi, operator sering menunda input kartu stok karena komputer kasir terletak di gedung sebelah. Masalah itu sederhana. Kami memindahkan pemindai barcode nirkabel ke meja pengemasan, lalu selisih data harian langsung turun drastis pada hari Kamis.",
    };

    const aiReport = runLocalAiStylometry([aiStylePara]);
    const humanReport = runLocalAiStylometry([humanStylePara]);
    assert.ok(
      aiReport.clicheHits.length >= 3,
      `Expected >= 3 AI cliche hits, got ${aiReport.clicheHits.join(", ")}`
    );
    assert.ok(
      aiReport.localScore > humanReport.localScore,
      `AI-patterned paragraph (${aiReport.localScore}) should score higher than natural human prose (${humanReport.localScore})`
    );
    assert.ok(
      aiReport.flaggedParagraphs.some((p) => p.paragraphIndex === 10),
      "AI-patterned paragraph #10 should appear in flaggedParagraphs"
    );

    const chatCtx = selectRelevantDocumentContext(
      "Cek konsistensi Bab 1 vs Kesimpulan mengenai stok gudang",
      metas36,
      2
    );
    assert.ok(
      chatCtx.headings.some((h) => h.includes("BAB 1")) &&
        chatCtx.headings.some((h) => h.includes("KESIMPULAN")),
      "selectRelevantDocumentContext must extract key document headings"
    );
    assert.equal(
      chatCtx.relevantParagraphs.length,
      2,
      "selectRelevantDocumentContext must honor maxParagraphs=2"
    );
    assert.ok(
      chatCtx.relevantParagraphs.some((p) => p.index === 1) &&
        chatCtx.relevantParagraphs.some((p) => p.index === 6),
      "Query asking Bab 1 vs Kesimpulan should balance intro (#1) and conclusion (#6)"
    );

    // Stratified + priority batch sampling across 60 paragraphs
    const longDocParas = Array.from({ length: 60 }, (_, idx) => ({
      index: idx * 2,
      text: `Paragraf uji lintas bab ke-${idx + 1} tentang sistem informasi gudang dan evaluasi.`,
    }));
    const repBatch = selectRepresentativeParagraphBatch(longDocParas, [90, 116], 25);
    assert.equal(repBatch.length, 25, "Representative batch must return exactly 25 items");
    assert.ok(
      repBatch.some((p) => p.index === 90) && repBatch.some((p) => p.index === 116),
      "Representative batch must prioritize flagged priorityIndexes (90, 116)"
    );
    assert.ok(
      repBatch[0].index <= 10 && repBatch[repBatch.length - 1].index >= 110,
      "Representative batch must span early chapters through final chapter"
    );
    for (let i = 1; i < repBatch.length; i++) {
      assert.ok(
        repBatch[i - 1].index < repBatch[i].index,
        "Representative batch must be sorted in ascending document order"
      );
    }

    // Chat endpoint must strip leading assistant (model) entries so Gemini contents starts with role: "user"
    const prevFetch36 = globalThis.fetch;
    const prevKeys36 = process.env.GEMINI_API_KEYS;
    let capturedChatPayload36 = null;
    try {
      process.env.GEMINI_API_KEYS = "test-chat-leading-model-key";
      globalThis.fetch = async (_url, init) => {
        capturedChatPayload36 = JSON.parse(String(init?.body ?? "{}"));
        return new Response(
          JSON.stringify({
            candidates: [
              {
                content: {
                  parts: [
                    {
                      text: JSON.stringify({
                        reply: "Jawaban pengujian berhasil.",
                        suggestedFollowUps: ["Tindak lanjut 1"],
                      }),
                    },
                  ],
                },
              },
            ],
          }),
          { status: 200, headers: { "Content-Type": "application/json" } }
        );
      };
      const chatRes36 = await aiAssistantPost(
        new Request("http://localhost/api/ai-assistant", {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            "x-forwarded-for": "10.0.0.99",
          },
          body: JSON.stringify({
            action: "chat",
            messages: [
              { role: "assistant", content: "Halo awal dari model" },
              { role: "user", content: "Bagaimana struktur Bab 1 laporan ini?" },
            ],
          }),
        })
      );
      assert.equal(chatRes36.status, 200, "Chat request after stripping leading assistant turn must succeed");
      assert.equal(
        capturedChatPayload36?.contents?.[0]?.role,
        "user",
        "First entry in sanitized Gemini chat contents must ALWAYS have role='user'"
      );
    } finally {
      globalThis.fetch = prevFetch36;
      if (prevKeys36 === undefined) delete process.env.GEMINI_API_KEYS;
      else process.env.GEMINI_API_KEYS = prevKeys36;
    }
  }

  // Test 37: Heading font (Times New Roman) & color (000000) across runs, linked Heading*Char, TOCHeading, numbering & theme1.xml
  {
    console.log("Test 37: Heading TNR font, black color, linked Char styles, numbering & theme1.xml cleanup...");
    const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const z37 = new JSZip();
    z37.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>`
    );
    z37.file(
      "word/theme/theme1.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="${A_NS}" name="Office Theme"><a:themeElements><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Aptos Display" panose="02110004020202020204"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Aptos" panose="02110004020202020204"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme></a:themeElements></a:theme>`
    );
    z37.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:link w:val="Heading1Char"/><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="2F5496" w:themeColor="accent1"/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="character" w:customStyle="1" w:styleId="Heading1Char"><w:name w:val="Heading 1 Char"/><w:link w:val="Heading1"/><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:b/><w:color w:val="2F5496" w:themeColor="accent1"/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:link w:val="Heading2Char"/><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="2F5496" w:themeColor="accent1"/><w:sz w:val="26"/></w:rPr></w:style><w:style w:type="character" w:customStyle="1" w:styleId="Heading2Char"><w:name w:val="Heading 2 Char"/><w:link w:val="Heading2"/><w:rPr><w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:b/><w:color w:val="2F5496" w:themeColor="accent1"/><w:sz w:val="26"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading5"><w:name w:val="heading 5"/><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:color w:val="2E74B5" w:themeColor="accent1"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:rPr><w:rFonts w:asciiTheme="majorHAnsi"/><w:color w:val="17365D"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:rPr><w:color w:val="2F5496" w:themeColor="accent1"/></w:rPr></w:style></w:styles>`
    );
    z37.file(
      "word/numbering.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading2"/><w:lvlText w:val="%1.%2"/><w:pPr><w:ind w:left="480" w:hanging="480"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:color w:val="2F5496" w:themeColor="accent1"/></w:rPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`
    );
    z37.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:pPr><w:pStyle w:val="TOCHeading"/><w:rPr><w:rStyle w:val="Heading1Char"/><w:color w:val="2F5496" w:themeColor="accent1"/></w:rPr></w:pPr><w:r><w:rPr><w:rStyle w:val="Heading1Char"/><w:rFonts w:ascii="Calibri"/><w:color w:val="2F5496"/></w:rPr><w:t>DAFTAR ISI</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading1"/><w:rPr><w:rStyle w:val="Heading1Char"/></w:rPr></w:pPr><w:r><w:rPr><w:rStyle w:val="Heading1Char"/></w:rPr><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading2"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:rPr><w:rStyle w:val="Heading2Char"/></w:rPr><w:t xml:space="preserve">Analisis </w:t></w:r><w:r><w:rPr><w:rStyle w:val="Heading2Char"/><w:i/></w:rPr><w:t>System</w:t></w:r></w:p><w:p><w:r><w:t>Paragraf isi penelitian ini disusun untuk menguji perataan serta font judul bab dan subbab.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`
    );

    const file37 = new File([await z37.generateAsync({ type: "nodebuffer" })], "heading-color-font.docx", {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    const skripsiRule37 = FORMAT_PRESETS.find((p) => p.id === "skripsi-4433");
    const kpStrict37 = {
      ...skripsiRule37,
      id: "custom-template-kp-37",
      badge: "Dari Template",
      autoCorrectStructure: false,
      headings: { ...skripsiRule37.headings, h1Pt: 12, h2Pt: 12, h3Pt: 12, chapterNumbering: "arabic" },
    };

    const auditBefore37 = await auditDocx(file37, skripsiRule37);
    assert.equal(auditBefore37.issues.some((i) => i.id === "font-family"), true, "Before fix must flag Heading1Char Calibri/Aptos font");
    assert.equal(auditBefore37.issues.some((i) => i.id === "font-size-color"), true, "Before fix must flag Heading1Char blue color");

    for (const [modeLabel, targetRule, useAc] of [
      ["Mode Murni", kpStrict37, false],
      ["Auto-Correct", skripsiRule37, true],
    ]) {
      const outBlob = await autoFixDocx(file37, targetRule, {
        autoCorrectStructure: useAc,
        mode: "standard",
      });
      const outZip = await JSZip.loadAsync(Buffer.from(await outBlob.arrayBuffer()));
      const outDoc = parser.parseFromString(await outZip.file("word/document.xml").async("text"), "application/xml");
      const outStyles = parser.parseFromString(await outZip.file("word/styles.xml").async("text"), "application/xml");
      const outNum = parser.parseFromString(await outZip.file("word/numbering.xml").async("text"), "application/xml");

      const outParas = directChildren(outDoc.getElementsByTagNameNS(W_NS, "body")[0], "p");
      for (const fragment of ["DAFTAR ISI", "PENDAHULUAN", "Analisis"]) {
        const p = outParas.find((el) => getParaText(el).includes(fragment));
        assert.ok(p, `[${modeLabel}] Missing heading '${fragment}'`);
        const pPr = directChild(p, "pPr");
        const pPrRPr = pPr ? directChild(pPr, "rPr") : null;
        if (pPrRPr) {
          assert.equal(directChild(pPrRPr, "rStyle"), null, `[${modeLabel}] '${fragment}' pPr/rPr must not keep Heading*Char rStyle`);
        }
        for (const r of directChildren(p, "r")) {
          const rPr = directChild(r, "rPr");
          assert.ok(rPr, `[${modeLabel}] '${fragment}' run must have explicit rPr`);
          assert.equal(directChild(rPr, "rStyle"), null, `[${modeLabel}] '${fragment}' run must clear Heading*Char rStyle`);
          const rf = directChild(rPr, "rFonts");
          assert.equal(attrW(rf, "ascii"), "Times New Roman", `[${modeLabel}] '${fragment}' ascii must be Times New Roman`);
          assert.equal(attrW(rf, "hAnsi"), "Times New Roman", `[${modeLabel}] '${fragment}' hAnsi must be Times New Roman`);
          assert.equal(attrW(rf, "asciiTheme"), null, `[${modeLabel}] '${fragment}' asciiTheme must be cleared`);
          const col = directChild(rPr, "color");
          assert.equal(attrW(col, "val"), "000000", `[${modeLabel}] '${fragment}' color must be 000000`);
          assert.equal(attrW(col, "themeColor"), null, `[${modeLabel}] '${fragment}' themeColor must be cleared`);
        }
      }

      // Inline italic inside partial-italic heading must remain intact
      const h2Para = outParas.find((el) => getParaText(el).includes("Analisis"));
      const italicRun = directChildren(h2Para, "r").find((r) => getParaTextLikeRun(r).includes("System"));
      assert.ok(italicRun && directChild(directChild(italicRun, "rPr"), "i"), `[${modeLabel}] inline italic run in heading must stay italic`);

      // Check linked character styles, Heading5, Title, TOCHeading in styles.xml
      const outStyleEls = Array.from(outStyles.getElementsByTagNameNS(W_NS, "style"));
      for (const sid of ["Heading1", "Heading1Char", "Heading2", "Heading2Char", "Heading5", "Title", "TOCHeading"]) {
        const st = outStyleEls.find((s) => attrW(s, "styleId") === sid);
        assert.ok(st, `[${modeLabel}] Missing style ${sid}`);
        const stRPr = directChild(st, "rPr");
        const rf = directChild(stRPr, "rFonts");
        const col = directChild(stRPr, "color");
        assert.equal(attrW(rf, "ascii"), "Times New Roman", `[${modeLabel}] Style ${sid} font must be Times New Roman`);
        assert.equal(attrW(rf, "asciiTheme"), null, `[${modeLabel}] Style ${sid} must strip asciiTheme`);
        assert.equal(attrW(col, "val"), "000000", `[${modeLabel}] Style ${sid} color must be 000000`);
        assert.equal(attrW(col, "themeColor"), null, `[${modeLabel}] Style ${sid} must strip themeColor`);
      }

      // Protected heading numbering abstractNumId=1 must preserve hanging="480" while fixing rPr font/color
      const abs1 = Array.from(outNum.getElementsByTagNameNS(W_NS, "abstractNum"))[0];
      const lvl0 = directChildren(abs1, "lvl")[0];
      assert.equal(attrW(directChild(directChild(lvl0, "pPr"), "ind"), "hanging"), "480", `[${modeLabel}] Heading numbering indent preserved`);
      assert.equal(attrW(directChild(directChild(lvl0, "rPr"), "rFonts"), "ascii"), "Times New Roman", `[${modeLabel}] Heading numbering label must be Times New Roman`);
      assert.equal(attrW(directChild(directChild(lvl0, "rPr"), "color"), "val"), "000000", `[${modeLabel}] Heading numbering label color must be 000000`);

      if (useAc) {
        const themeOut = await outZip.file("word/theme/theme1.xml").async("text");
        assert.ok(
          themeOut.includes('typeface="Times New Roman"') && !themeOut.includes("Aptos Display"),
          "Auto-Correct must sync majorFont/minorFont in word/theme/theme1.xml to Times New Roman"
        );
        const auditAfter37 = await auditDocx(
          new File([await outBlob.arrayBuffer()], "after37.docx", { type: outBlob.type }),
          targetRule
        );
        assert.equal(
          auditAfter37.issues.filter((i) => i.id === "font-family" || i.id === "font-size-color" || i.id === "headings").length,
          0,
          `Auto-Correct font/color/headings audit issues should be 0, got: ${JSON.stringify(auditAfter37.issues)}`
        );
      }
    }

    // Template extractor: 1 stray blue H1 out of 3 must NOT poison h1Color
    const zTplColor = new JSZip();
    zTplColor.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    zTplColor.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:color w:val="000000"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/></w:style></w:styles>`
    );
    zTplColor.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:color w:val="2F5496"/></w:rPr><w:t>BAB I</w:t></w:r></w:p><w:p><w:r><w:t>Paragraf isi laporan akademik pertama yang cukup panjang untuk mendeteksi ukuran font dan jenis huruf.</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t>BAB II</w:t></w:r></w:p><w:p><w:r><w:t>Paragraf isi laporan akademik kedua yang menjelaskan metodologi penelitian secara sistematis.</w:t></w:r></w:p><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:rPr><w:color w:val="000000"/></w:rPr><w:t>BAB III</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`
    );
    const tplColorRes = await extractRuleFromTemplate(
      new File([await zTplColor.generateAsync({ type: "nodebuffer" })], "tpl-stray-color.docx", {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      })
    );
    assert.equal(tplColorRes.rule.headings.h1Color, undefined, "1 stray blue H1 out of 3 must keep h1Color black/undefined");
  }

  // Test 38: ChatMarkdown plain-copy sanitizer
  {
    console.log("Test 38: ChatMarkdown stripMarkdownForPlainCopy preserves citations & numbers...");
    const sampleMd = [
      "## Rekomendasi Perbaikan (Murod et al., 2024)",
      "",
      "1. **Penelitian Kuantitatif**",
      "  * Menggunakan uji statistik `p < 0.05` dengan rasio 5 * 3 = 15 sampel.",
      "  * Memperbaiki istilah *framework* di **Bab 2**.",
      "2. **Konsistensi Abstrak**",
      "> Pastikan jumlah kata antara 150–200 kata sesuai pedoman 2026.",
      "* Gunakan spasi 1.5 pada tabel ringkasan.",
    ].join("\n");

    const plain = stripMarkdownForPlainCopy(sampleMd);
    assert.ok(!plain.includes("**"), `Plain copy must strip '**' markers, got:\n${plain}`);
    assert.ok(!plain.includes("`"), `Plain copy must strip inline code backticks, got:\n${plain}`);
    assert.ok(!plain.startsWith("##"), `Plain copy must strip leading heading '#', got:\n${plain}`);
    assert.ok(plain.includes("(Murod et al., 2024)"), "Plain copy must preserve citations intact");
    assert.ok(plain.includes("5 * 3 = 15"), "Plain copy must not break math expressions");
    assert.ok(plain.includes("  - Menggunakan uji statistik p < 0.05"), "Plain copy must normalize indented '* ' bullet to '  - '");
    assert.ok(plain.includes("- Gunakan spasi 1.5 pada tabel ringkasan."), "Plain copy must normalize top-level '* ' bullet to '- '");
    assert.ok(plain.includes("1. Penelitian Kuantitatif"), "Plain copy must preserve ordered numbers");
  }

  // Test 39: Turnitin-grade full-doc extraction, Winnowing + gap bridging, sliding-window stylometry & paraphrase verifier
  {
    console.log("Test 39: Turnitin similarity filters, gap bridging, sliding-window AI & paraphrase verifier...");

    // 1. Inspect table cells + abstract + body + bibliography in DOCX
    const z39 = new JSZip();
    z39.file(
      "[Content_Types].xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    );
    z39.file(
      "word/styles.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
    );
    z39.file(
      "word/document.xml",
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>KATA PENGANTAR</w:t></w:r></w:p><w:p><w:r><w:t>Puji syukur penulis panjatkan ke hadirat Tuhan Yang Maha Esa atas selesainya laporan ini.</w:t></w:r></w:p><w:p><w:r><w:t>ABSTRAK</w:t></w:r></w:p><w:p><w:r><w:t>Penelitian ini mengkaji implementasi sistem informasi manajemen inventori gudang berbasis web secara menyeluruh.</w:t></w:r></w:p><w:p><w:r><w:t>BAB 1 PENDAHULUAN</w:t></w:r></w:p><w:p><w:r><w:t>Sistem pencatatan persediaan material produksi mengalami hambatan keterlambatan pelaporan harian secara signifikan dan berulang pada akhir kuartal pertama.</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>Prosedur verifikasi kartu stok gudang harian dilakukan oleh kepala shift setiap sore sebelum penutupan.</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>DAFTAR PUSTAKA</w:t></w:r></w:p><w:p><w:r><w:t>Murod, A., et al. (2024). Manajemen Rantai Pasok Digital. Jakarta: Penerbit Akademika Press.</w:t></w:r></w:p></w:body></w:document>`
    );
    const scannableBlocks39 = await inspectScannableDocxBlocks(
      new Blob([await z39.generateAsync({ type: "arraybuffer" })], {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      })
    );
    const scannableParas39 = extractAllScannableParagraphs(scannableBlocks39);
    assert.ok(scannableParas39.some((p) => p.sectionType === "abstract"), "Must extract Abstract section");
    assert.ok(scannableParas39.some((p) => p.sectionType === "body"), "Must extract Body section");
    assert.ok(scannableParas39.some((p) => p.sectionType === "table" && p.editable === false), "Must extract narrative table cells as non-editable");
    assert.ok(scannableParas39.some((p) => p.sectionType === "bibliography"), "Must tag bibliography section");

    // 2. Turnitin similarity + gap bridging + filters
    const parasTurnitin = [
      {
        index: 0,
        surgicalParagraphIndex: 0,
        sectionType: "body",
        editable: true,
        text: "Sistem manajemen inventori berbasis cloud dirancang untuk memantau pergerakan bahan baku secara realtime, mempercepat rekonsiliasi stok gudang pada akhir pekan secara akurat.",
      },
      {
        index: 1,
        surgicalParagraphIndex: 1,
        sectionType: "body",
        editable: true,
        text: 'Menurut pakar, "perancangan arsitektur basis data relasional wajib menerapkan normalisasi tahap ketiga agar anomali pembaruan data dapat dicegah". Kalimat lanjutan observasi bengkel ditulis mandiri oleh penulis.',
      },
      {
        index: 2,
        surgicalParagraphIndex: 2,
        sectionType: "bibliography",
        editable: true,
        text: "Murod, A., & Pratama, B. (2024). Perancangan Sistem Informasi Inventori Terpadu Pada Perusahaan Manufaktur Nasional.",
      },
    ];

    const sourcesTurnitin = [
      {
        id: "src-1",
        title: "Jurnal Cloud Inventori",
        url: "https://openalex.org/W123",
        sourceType: "academic",
        // Has 2 matching chunks separated by 2 synonym-swapped words ("secara realtime," replaced by "di gudang," -> <= 3 words gap)
        text: "Sistem manajemen inventori berbasis cloud dirancang untuk memantau pergerakan bahan baku utama pabrik mempercepat rekonsiliasi stok gudang pada akhir pekan secara akurat dan konsisten.",
      },
      {
        id: "src-quote",
        title: "Buku Normalisasi Database",
        url: "https://example.org/db",
        sourceType: "web",
        text: "perancangan arsitektur basis data relasional wajib menerapkan normalisasi tahap ketiga agar anomali pembaruan data dapat dicegah",
      },
      {
        id: "src-bib",
        title: "Referensi Jurnal Nasional",
        sourceType: "academic",
        text: "Murod, A., & Pratama, B. (2024). Perancangan Sistem Informasi Inventori Terpadu Pada Perusahaan Manufaktur Nasional.",
      },
      {
        id: "src-small",
        title: "Sumber Pendek",
        sourceType: "web",
        text: "observasi bengkel ditulis mandiri oleh penulis",
      },
    ];

    const repAll = computeTurnitinSimilarityReport(parasTurnitin, sourcesTurnitin, {
      excludeBibliography: false,
      excludeQuotes: false,
      excludeSmallMatchesWords: 0,
    });
    assert.ok(repAll.paragraphs[0].spans.length === 1, `Gap bridging (<=3 swapped words) must merge into 1 continuous span, got ${repAll.paragraphs[0].spans.length}`);
    assert.ok(repAll.academicPercent > 0 && repAll.internetPercent > 0, "Must compute academic and internet breakdown percentages");

    const repNoBibNoQuotes = computeTurnitinSimilarityReport(parasTurnitin, sourcesTurnitin, {
      excludeBibliography: true,
      excludeQuotes: true,
      excludeSmallMatchesWords: 8,
    });
    assert.equal(repNoBibNoQuotes.paragraphs[2].matchedWords, 0, "Exclude Bibliography must zero bibliography matches");
    assert.equal(
      repNoBibNoQuotes.topSources.some((s) => s.id === "src-quote"),
      false,
      "Exclude Quotes must drop quote-only matches"
    );
    assert.equal(
      repNoBibNoQuotes.topSources.some((s) => s.id === "src-small"),
      false,
      "Exclude Small Matches (< 8 words) must drop tiny matches"
    );

    // 3. Sliding-window stylometry & < 300 word flag
    const shortProseWin = buildOverlappingProseWindows(scannableParas39, 180, 110);
    assert.equal(shortProseWin.belowMinimumWordCount, true, "Prose under 300 words must set belowMinimumWordCount");
    assert.ok(
      shortProseWin.windows.every((w) => !w.text.includes("Penerbit Akademika Press") && !w.text.includes("Puji syukur")),
      "Overlapping prose windows must exclude bibliography and frontmatter"
    );

    const spinnerParas = [
      {
        index: 0,
        sectionType: "body",
        editable: true,
        text: "Selain itu, organisasi modern memanfaatkan kecerdasan buatan guna merealisasikan efisiensi kerja secara komprehensif. Kendati demikian, implementasi sistem bertransformasi secara signifikan demi optimalisasi berkelanjutan. Lebih lanjut, hal ini menunjukkan bahwa kerangka kerja digital memainkan peran krusial. Dengan demikian, perusahaan mengimplementasikan mekanisme evaluasi yang dapat disimpulkan bahwa sangat penting untuk dicatat.",
      },
    ];
    const spinnerWin = buildOverlappingProseWindows(spinnerParas, 180, 110);
    const spinnerReport = runTurnitinStylometryWindows(spinnerWin.windows);
    assert.ok(spinnerReport.paraphraseFootprintHits.length >= 2, "Must detect AI paraphraser / spinner footprints");
    assert.ok(spinnerReport.localAiPercent >= 35 && spinnerReport.localParaphrasePercent >= 40, "Must score spinner + AI clichés accurately");

    // 4. Paraphrase verifier & word diff
    const origP = "Sistem informasi manajemen inventori dirancang untuk mengurangi kesalahan pencatatan stok gudang pada perusahaan manufaktur modern.";
    const weakP = "Sistem informasi manajemen inventori dibuat guna mengurangi kesalahan pencatatan stok gudang pada perusahaan manufaktur saat ini.";
    const strongP = "Pencatatan ketersediaan bahan baku di pabrik kerap meleset sehingga perlu ditangani lewat perangkat lunak pemantau terpusat yang merekam mutasi barang secara otomatis.";
    const verWeak = verifyParaphraseQuality(origP, weakP);
    const verStrong = verifyParaphraseQuality(origP, strongP);
    assert.equal(verWeak.needsStrongerRewrite, true, `Near-copy rewrite (${verWeak.ngram4OverlapOriginal}% 4-gram) must trigger needsStrongerRewrite`);
    assert.equal(verStrong.needsStrongerRewrite, false, `Structural rewrite (${verStrong.ngram4OverlapOriginal}% 4-gram) must pass verifier`);
    assert.ok(verStrong.wordChangeRatio >= 50 && verStrong.diffSegments.length > 0, "Verifier must return change ratio & diff segments");
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
