import JSZip from "jszip";
import type { FormatRule } from "@/types/format";
import {
  BIB_HEADING_RE,
  CAPTION_PATTERN_RE,
  CAPTION_PROSE_VERBS_RE,
  STOP_AFTER_BIB_RE,
  getParagraphDominantMonospaceFont,
  isStandaloneCodeOrSqlText,
  parseBibliographyEntry,
  type BibEntryParsed,
} from "./docxClassifier";
import { ensureSettingsUpdateFields } from "./docx/stylesAndSettings";
import {
  M_NS,
  PPR_SEQUENCE,
  W_NS,
  XML_NS,
  applyRunFormatting,
  clearHeadingStyle,
  cmToTwip,
  findDirectChild,
  findDirectChildren,
  getOrCreateFirstChild,
  getOrCreateOrderedChild,
  getWAttr,
  hasParagraphDrawing,
  parseStylesContext,
  removeDirectChildren,
  resolveStyleProp,
  setAlignment,
  setIndent,
  setSpacing,
  setWAttr,
  sortChildrenBySequence,
  type ResolvedStyleContext,
} from "./ooxml";

export type ParagraphAlign = "left" | "center" | "right" | "both";
export type ParagraphRole = "body" | "h2" | "h3" | "caption";

export interface SurgicalEdit {
  paragraphIndex: number;
  action: "replace-text" | "delete" | "delete_paragraph" | "set-align" | "set-role";
  text?: string;
  align?: ParagraphAlign;
  role?: ParagraphRole;
}

export interface EditableParagraphMeta {
  paragraphIndex: number;
  text: string;
  align: ParagraphAlign;
  currentRole?: ParagraphRole;
  editable: boolean;
  deletable: boolean;
  lockReason?: string;
}

const VALID_ALIGNS = new Set<ParagraphAlign>(["left", "center", "right", "both"]);
const VALID_ROLES = new Set<ParagraphRole>(["body", "h2", "h3", "caption"]);

const SKIPPED_TEXT_CONTAINERS = new Set([
  "pPr",
  "rPr",
  "del",
  "delText",
  "instrText",
  "delInstrText",
  "oMath",
  "oMathPara",
  "drawing",
  "pict",
  "object",
  "fallback",
]);

function normalizeParagraphAlign(raw: string | undefined | null): ParagraphAlign {
  if (!raw) return "left";
  const lower = raw.toLowerCase();
  if (lower === "start") return "left";
  if (lower === "end") return "right";
  if (VALID_ALIGNS.has(lower as ParagraphAlign)) {
    return lower as ParagraphAlign;
  }
  return "left";
}

function resolveParagraphAlign(
  p: Element,
  styleCtx: ResolvedStyleContext | null
): ParagraphAlign {
  const pPr = findDirectChild(p, "pPr");
  const jcRaw = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val");
  if (jcRaw) return normalizeParagraphAlign(jcRaw);
  const pStyleVal = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
  const styleJc = styleCtx ? resolveStyleProp(styleCtx, pStyleVal, "jc") : undefined;
  return normalizeParagraphAlign(styleJc);
}

function getParagraphLockFlags(p: Element): {
  hasMath: boolean;
  hasMedia: boolean;
  hasFieldOrLink: boolean;
  hasSectPr: boolean;
} {
  let hasMath = false;
  let hasMedia = false;
  let hasFieldOrLink = false;
  let hasSectPr = false;

  const walk = (node: Node) => {
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const ln = el.localName;
    const ns = el.namespaceURI;

    if (ln === "sectPr" && ns === W_NS) {
      hasSectPr = true;
    } else if (
      (ns === M_NS || ln === "oMath" || ln === "oMathPara") &&
      (ln === "oMath" || ln === "oMathPara")
    ) {
      hasMath = true;
    } else if (
      ns === W_NS &&
      (ln === "drawing" || ln === "pict" || ln === "object")
    ) {
      hasMedia = true;
    } else if (
      ns === W_NS &&
      (ln === "hyperlink" ||
        ln === "fldSimple" ||
        ln === "fldChar" ||
        ln === "instrText")
    ) {
      hasFieldOrLink = true;
    }

    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i]);
    }
  };

  for (let i = 0; i < p.childNodes.length; i++) {
    walk(p.childNodes[i]);
  }

  return { hasMath, hasMedia, hasFieldOrLink, hasSectPr };
}

function getParagraphLockReason(p: Element): string | undefined {
  const { hasMath, hasMedia, hasFieldOrLink, hasSectPr } = getParagraphLockFlags(p);
  if (hasSectPr) return "Dikunci: berisi pemisah halaman/section";
  if (hasMath) return "Dikunci: berisi rumus matematika";
  if (hasMedia) return "Dikunci: berisi gambar/diagram";
  if (hasFieldOrLink) return "Dikunci: berisi tautan atau field otomatis Word";
  return undefined;
}

function extractVisibleEditableText(p: Element): string {
  const parts: string[] = [];

  const walk = (node: Node) => {
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const ln = el.localName;

    if (SKIPPED_TEXT_CONTAINERS.has(ln)) return;

    if (el.namespaceURI === W_NS) {
      if (ln === "t") {
        parts.push(el.textContent ?? "");
        return;
      }
      if (ln === "br" || ln === "cr") {
        parts.push("\n");
        return;
      }
      if (ln === "tab") {
        parts.push("\t");
        return;
      }
      if (ln === "noBreakHyphen") {
        parts.push("-");
        return;
      }
    }

    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i]);
    }
  };

  for (let i = 0; i < p.childNodes.length; i++) {
    walk(p.childNodes[i]);
  }

  return parts.join("");
}

function findFirstVisibleRunRPr(p: Element): Element | null {
  const runs = findDirectChildren(p, "r");
  let fallbackRPr: Element | null = null;
  for (const r of runs) {
    const rPr = findDirectChild(r, "rPr");
    if (!fallbackRPr && rPr) fallbackRPr = rPr;
    const hasContent =
      findDirectChildren(r, "t").some((t) => (t.textContent ?? "").length > 0) ||
      findDirectChild(r, "br") !== null ||
      findDirectChild(r, "tab") !== null;
    if (hasContent && rPr) return rPr;
  }
  return fallbackRPr;
}

async function loadDocumentPackage(docxBlob: Blob) {
  const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new Error("Struktur XML pada word/document.xml rusak atau tidak valid.");
  }

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    throw new Error("Struktur <w:body> tidak ditemukan pada word/document.xml.");
  }

  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  const themeFile = zip.file("word/theme/theme1.xml");
  const themeDoc = themeFile
    ? parser.parseFromString(await themeFile.async("text"), "application/xml")
    : null;
  const styleCtx = stylesDoc ? parseStylesContext(stylesDoc, themeDoc) : null;

  return { zip, doc, body, styleCtx };
}

function resolveCurrentRole(
  p: Element,
  text: string,
  align: ParagraphAlign
): ParagraphRole | undefined {
  const pPr = findDirectChild(p, "pPr");
  const pStyle = (getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "").toLowerCase();
  const ol = getWAttr(pPr ? findDirectChild(pPr, "outlineLvl") : null, "val");

  if (pStyle === "heading1" || pStyle === "heading4" || pStyle === "heading5" || ol === "0") {
    return undefined;
  }
  if (pStyle === "heading2" || ol === "1") return "h2";
  if (pStyle === "heading3" || ol === "2") return "h3";
  if (
    pStyle === "caption" ||
    (align === "center" &&
      /^(?:Tabel|Table|Gambar|Figure|Bagan|Grafik|Lampiran)\s+\d/i.test(text.trim()))
  ) {
    return "caption";
  }
  return "body";
}

/**
 * Menginspeksi seluruh paragraf direct child <w:body>/<w:p> beserta kunci keamanan edit.
 */
export async function inspectEditableParagraphs(
  docxBlob: Blob
): Promise<EditableParagraphMeta[]> {
  const { body, styleCtx } = await loadDocumentPackage(docxBlob);
  const paragraphs = findDirectChildren(body, "p");

  return paragraphs.map((p, paragraphIndex) => {
    const lockReason = getParagraphLockReason(p);
    const editable = lockReason === undefined;
    const text = extractVisibleEditableText(p);
    const align = resolveParagraphAlign(p, styleCtx);
    const currentRole = resolveCurrentRole(p, text, align);
    return {
      paragraphIndex,
      text,
      align,
      ...(currentRole ? { currentRole } : {}),
      editable,
      deletable: editable,
      ...(lockReason ? { lockReason } : {}),
    };
  });
}

/**
 * Menerapkan satu operasi edit bedah OOXML pada paragraf target tanpa merusak struktur Word.
 */
export async function applySurgicalEdit(
  docxBlob: Blob,
  edit: SurgicalEdit,
  rule?: FormatRule
): Promise<Blob> {
  const { zip, doc, body } = await loadDocumentPackage(docxBlob);
  const paragraphs = findDirectChildren(body, "p");

  if (
    !Number.isInteger(edit.paragraphIndex) ||
    edit.paragraphIndex < 0 ||
    edit.paragraphIndex >= paragraphs.length
  ) {
    throw new Error("Paragraf target tidak ditemukan pada dokumen.");
  }

  const targetP = paragraphs[edit.paragraphIndex];
  const lockFlags = getParagraphLockFlags(targetP);
  const lockReason =
    edit.action === "delete_paragraph"
      ? lockFlags.hasMath
        ? "Dikunci: berisi rumus matematika"
        : lockFlags.hasMedia
          ? "Dikunci: berisi gambar/diagram"
          : lockFlags.hasFieldOrLink
            ? "Dikunci: berisi tautan atau field otomatis Word"
            : undefined
      : getParagraphLockReason(targetP);
  if (lockReason) {
    throw new Error(
      `Paragraf tidak dapat diubah karena dilindungi (${lockReason}).`
    );
  }

  if (edit.action === "delete") {
    body.removeChild(targetP);
  } else if (edit.action === "delete_paragraph") {
    const targetPPr = findDirectChild(targetP, "pPr");
    const targetSectPr = targetPPr ? findDirectChild(targetPPr, "sectPr") : null;
    if (targetSectPr && targetPPr) {
      // Cari paragraf sebelumnya di body yang tidak memiliki sectPr sendiri untuk menerima migrasi <w:sectPr>
      let prevP: Element | null = null;
      let cursor = targetP.previousSibling;
      while (cursor) {
        if (cursor.nodeType === 1 && (cursor as Element).localName === "p") {
          prevP = cursor as Element;
          break;
        }
        if (cursor.nodeType === 1 && (cursor as Element).localName === "tbl") {
          break;
        }
        cursor = cursor.previousSibling;
      }
      const prevPPr = prevP ? findDirectChild(prevP, "pPr") : null;
      const prevAlreadyHasSect = Boolean(prevPPr && findDirectChild(prevPPr, "sectPr"));

      if (prevP && !prevAlreadyHasSect) {
        targetPPr.removeChild(targetSectPr);
        const destPPr = getOrCreateFirstChild(doc, prevP, "pPr");
        destPPr.appendChild(targetSectPr);
        sortChildrenBySequence(destPPr, PPR_SEQUENCE);
        body.removeChild(targetP);
      } else {
        // Jika tidak ada paragraf sebelumnya yang aman, pertahankan node <w:sectPr> sebagai pemisah kosong
        for (const ch of Array.from(targetP.childNodes)) {
          if (ch.nodeType !== 1) continue;
          const el = ch as Element;
          if (el.localName !== "pPr" && el.localName !== "bookmarkStart" && el.localName !== "bookmarkEnd") {
            targetP.removeChild(el);
          }
        }
      }
    } else {
      body.removeChild(targetP);
    }
  } else if (edit.action === "replace-text") {
    const nextText = (edit.text ?? "").replace(/\r\n/g, "\n");
    const clonedRPr = findFirstVisibleRunRPr(targetP);
    const clonedRPrNode = clonedRPr ? clonedRPr.cloneNode(true) : null;

    // Pertahankan posisi sisip tepat sebelum node penutup non-run pertama setelah run (mis. <w:bookmarkEnd>)
    let insertBeforeNode: ChildNode | null = null;
    let seenRun = false;
    for (let i = 0; i < targetP.childNodes.length; i++) {
      const ch = targetP.childNodes[i];
      if (ch.nodeType !== 1) continue;
      const el = ch as Element;
      const isRemovableContent =
        el.namespaceURI === W_NS &&
        (el.localName === "r" || el.localName === "proofErr");
      if (isRemovableContent) {
        seenRun = true;
      } else if (seenRun && insertBeforeNode === null) {
        insertBeforeNode = el;
      }
    }

    for (const child of Array.from(targetP.childNodes)) {
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      if (
        el.namespaceURI === W_NS &&
        (el.localName === "r" || el.localName === "proofErr")
      ) {
        targetP.removeChild(el);
      }
    }

    const newRun = doc.createElementNS(W_NS, "w:r");
    if (clonedRPrNode) {
      newRun.appendChild(clonedRPrNode);
    }

    const lines = nextText.split("\n");
    for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
      if (lineIdx > 0) {
        newRun.appendChild(doc.createElementNS(W_NS, "w:br"));
      }
      const tabSegments = lines[lineIdx].split("\t");
      for (let tabIdx = 0; tabIdx < tabSegments.length; tabIdx++) {
        if (tabIdx > 0) {
          newRun.appendChild(doc.createElementNS(W_NS, "w:tab"));
        }
        const seg = tabSegments[tabIdx];
        if (seg.length > 0 || (lines.length === 1 && tabSegments.length === 1)) {
          const tEl = doc.createElementNS(W_NS, "w:t");
          tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
          tEl.textContent = seg;
          newRun.appendChild(tEl);
        }
      }
    }

    targetP.insertBefore(newRun, insertBeforeNode);
  } else if (edit.action === "set-align") {
    if (!edit.align || !VALID_ALIGNS.has(edit.align)) {
      throw new Error("Nilai perataan paragraf tidak valid.");
    }
    const pPr = getOrCreateFirstChild(doc, targetP, "pPr");
    setAlignment(doc, pPr, edit.align);
    sortChildrenBySequence(pPr, PPR_SEQUENCE);
  } else if (edit.action === "set-role") {
    if (!edit.role || !VALID_ROLES.has(edit.role)) {
      throw new Error("Peran blok paragraf tidak valid.");
    }
    const pPr = getOrCreateFirstChild(doc, targetP, "pPr");
    const prevPStyle = getWAttr(findDirectChild(pPr, "pStyle"), "val") ?? "";
    const wasHeading =
      /^(?:heading|judul)/i.test(prevPStyle) ||
      findDirectChild(pPr, "outlineLvl") !== null;

    const font = rule?.fontFamily ?? "Times New Roman";
    const bodyPt = rule?.fontSizePt ?? 12;
    const bodyHalfPt = Math.round(bodyPt * 2);
    const lineSpacing = rule?.lineSpacing ?? 1.5;
    const lineTwip = Math.round(lineSpacing * 240);
    const spaceAfterTwip = Math.round((rule?.spaceAfterPt ?? 6) * 20);
    const firstLineTwip = cmToTwip(rule?.firstLineIndentCm ?? 1.0);
    const h2HalfPt = Math.round((rule?.headings.h2Pt ?? bodyPt) * 2);
    const h3HalfPt = Math.round((rule?.headings.h3Pt ?? bodyPt) * 2);
    const bodyAlign = rule?.justifyBody === false ? "left" : "both";

    if (edit.role === "body") {
      clearHeadingStyle(pPr);
      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Normal");
      removeDirectChildren(pPr, "keepNext");
      if (wasHeading) {
        removeDirectChildren(pPr, "numPr");
      }
      setAlignment(doc, pPr, bodyAlign);
      setSpacing(doc, pPr, lineTwip, 0, spaceAfterTwip);
      setIndent(doc, pPr, { left: 0, firstLine: firstLineTwip });
      applyRunFormatting(doc, targetP, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        bold: false,
        caps: false,
      });
    } else if (edit.role === "h2") {
      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading2");
      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "1");
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      setAlignment(doc, pPr, "left");
      setSpacing(doc, pPr, lineTwip, 200, 120);
      if (!findDirectChild(pPr, "numPr")) {
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
      }
      applyRunFormatting(doc, targetP, {
        font,
        sizeHalfPt: h2HalfPt,
        color: "000000",
        bold: true,
        italic: false,
        caps: false,
      });
    } else if (edit.role === "h3") {
      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading3");
      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "2");
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      setAlignment(doc, pPr, "left");
      setSpacing(doc, pPr, lineTwip, 140, 80);
      if (!findDirectChild(pPr, "numPr")) {
        setIndent(doc, pPr, {
          left: rule?.headings.indentSubheadings ? 340 : 0,
          firstLine: 0,
        });
      }
      applyRunFormatting(doc, targetP, {
        font,
        sizeHalfPt: h3HalfPt,
        color: "000000",
        bold: true,
        italic: Boolean(rule?.headings.h3Italic),
        caps: false,
      });
    } else {
      // caption
      clearHeadingStyle(pPr);
      if (wasHeading) {
        removeDirectChildren(pPr, "numPr");
      }
      removeDirectChildren(pPr, "keepNext");
      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Caption");
      setAlignment(doc, pPr, "center");
      setSpacing(doc, pPr, 240, 80, 80);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      applyRunFormatting(doc, targetP, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
    }

    sortChildrenBySequence(pPr, PPR_SEQUENCE);
  } else {
    throw new Error("Aksi edit tidak dikenali.");
  }

  const serializer = new XMLSerializer();
  zip.file("word/document.xml", serializer.serializeToString(doc), {
    createFolders: false,
  });

  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || name.endsWith("/")) {
      delete zip.files[name];
    }
  }

  return await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

/**
 * Mengurutkan paragraf entri Daftar Pustaka secara alfabetis (A–Z) berdasarkan `sortKey`
 * pada masing-masing segmen kontigu entri yang valid di `<w:body>`, tanpa menyentuh heading,
 * sub-label kategori, tabel, lampiran, atau paragraf yang memuat `<w:sectPr>`.
 */
export async function sortBibliographyAlphabetically(
  docxBlob: Blob
): Promise<{ blob: Blob; movedCount: number }> {
  const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    return { blob: docxBlob, movedCount: 0 };
  }

  const parser = new DOMParser();
  const doc = parser.parseFromString(
    await docFile.async("text"),
    "application/xml"
  );
  if (doc.getElementsByTagName("parsererror").length > 0) {
    return { blob: docxBlob, movedCount: 0 };
  }

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    return { blob: docxBlob, movedCount: 0 };
  }

  const directChildren = Array.from(body.childNodes).filter(
    (node): node is Element => node.nodeType === 1
  );

  let inBibSection = false;
  let movedCount = 0;
  let pIdx = 0;
  let currentRun: Array<{ el: Element; parsed: BibEntryParsed }> = [];

  const flushRun = () => {
    if (currentRun.length >= 2) {
      const indexed = currentRun.map((item, origIdx) => ({ ...item, origIdx }));
      const sorted = [...indexed].sort(
        (a, b) =>
          a.parsed.sortKey.localeCompare(b.parsed.sortKey, "en") ||
          a.origIdx - b.origIdx
      );
      let runMoved = 0;
      for (let i = 0; i < indexed.length; i++) {
        if (sorted[i].el !== indexed[i].el) {
          runMoved++;
        }
      }
      if (runMoved > 0) {
        movedCount += runMoved;
        const markers = indexed.map((entry) => {
          const marker = doc.createElementNS(W_NS, "w:p");
          body.insertBefore(marker, entry.el);
          return marker;
        });
        for (let i = 0; i < sorted.length; i++) {
          body.insertBefore(sorted[i].el, markers[i]);
          body.removeChild(markers[i]);
        }
      }
    }
    currentRun = [];
  };

  for (const child of directChildren) {
    if (child.localName !== "p") {
      if (inBibSection) {
        flushRun();
      }
      continue;
    }

    const rawText = extractVisibleEditableText(child);
    const txt = rawText.replace(/\s+/g, " ").trim();

    if (!inBibSection) {
      if (BIB_HEADING_RE.test(txt)) {
        inBibSection = true;
      }
      pIdx++;
      continue;
    }

    if (STOP_AFTER_BIB_RE.test(txt)) {
      flushRun();
      break;
    }

    if (getParagraphLockFlags(child).hasSectPr) {
      flushRun();
      pIdx++;
      continue;
    }

    if (!txt) {
      pIdx++;
      continue;
    }

    const pPr = findDirectChild(child, "pPr");
    const pStyleVal =
      getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    if (/^heading\s*[1-6]$/i.test(pStyleVal) || BIB_HEADING_RE.test(txt)) {
      flushRun();
      pIdx++;
      continue;
    }

    const parsed = parseBibliographyEntry(txt, pIdx);
    pIdx++;
    if (parsed) {
      currentRun.push({ el: child, parsed });
    } else {
      flushRun();
    }
  }

  flushRun();

  if (movedCount === 0) {
    return { blob: docxBlob, movedCount: 0 };
  }

  const serializer = new XMLSerializer();
  zip.file("word/document.xml", serializer.serializeToString(doc), {
    createFolders: false,
  });

  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || name.endsWith("/")) {
      delete zip.files[name];
    }
  }

  const outBlob = await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  return { blob: outBlob, movedCount };
}

export interface DetectedCaptionRecord {
  paragraphIndex: number;
  kind: "table" | "figure";
  rawLabel: string;
  number: string;
  title: string;
  fullText: string;
  chapterNum: number;
  appendixPrefix: string | null;
  position: "above" | "below" | "unpaired";
  el: Element;
  numberStartOffset: number;
  numberEndOffset: number;
}

const CAPTION_DETAIL_RE =
  /^(\s*(Tabel|Table|Gambar|Figure|Fig\.?)\s+)([A-Z]\.?\d+|\d+(?:\.\d+)*|[IVX]+)(.*)$/i;

const CAPTION_NON_TITLE_PROSE_RE =
  /^\s+(?:memiliki|terdiri|berfungsi|digunakan|diperoleh|menghasilkan|mengalami|dapat|bisa|akan|telah|sudah|masih|harus|perlu|tidak|belum|hanya|juga|sebagai|mempunyai)\b/i;

const WORD_LIST_HEADING_RE =
  /^(?:DAFTAR\s+(?:ISI|TABEL|GAMBAR)|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(?:TABLES|FIGURES))\s*:?\s*$/i;

const CAPTION_FRONT_MATTER_HEADING_RE =
  /^(?:KATA\s+PENGANTAR|PRAKATA|INTISARI|ABSTRAK|ABSTRACT|RINGKASAN|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|SINGKATAN|SIMBOL|ISTILAH|GLOSARIUM)|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(?:TABLES|FIGURES)|PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?|APPENDIX(?:\s+(?:[A-Z]|\d+))?)\s*:?\s*$/i;

const CAPTION_CHAPTER_HEADING_RE = /^(?:BAB|CHAPTER)\s+([IVXLCDM]+|\d+)\b/i;

const CAPTION_APPENDIX_HEADING_RE = /^(?:LAMPIRAN|APPENDIX)\s+([A-Z])\b/i;

const CAPTION_TOC_LEADER_RE = /\.{3,}\s*(?:\d+|[ivxlcdm]+)\s*$/i;
const CAPTION_TOC_TAB_PAGE_RE = /\t+\s*(?:\d+|[ivxlcdm]+)\s*$/i;

function parseChapterRomanOrArabic(raw: string): number {
  const upper = raw.trim().toUpperCase();
  if (/^\d+$/.test(upper)) return Number(upper);
  const vals: Record<string, number> = { I: 1, V: 5, X: 10, L: 50, C: 100 };
  let total = 0;
  for (let i = 0; i < upper.length; i++) {
    const cur = vals[upper[i]] ?? 0;
    const nxt = vals[upper[i + 1]] ?? 0;
    if (!cur) return 0;
    total += cur < nxt ? -cur : cur;
  }
  return total;
}

function elementHasMediaOrDrawing(el: Element): boolean {
  return (
    hasParagraphDrawing(el) ||
    el.getElementsByTagNameNS(W_NS, "object").length > 0 ||
    el.getElementsByTagName("v:imagedata").length > 0 ||
    el.getElementsByTagName("a:blip").length > 0
  );
}

function paragraphHasTocField(p: Element): boolean {
  const fldSimples = p.getElementsByTagNameNS(W_NS, "fldSimple");
  for (let i = 0; i < fldSimples.length; i++) {
    const instr = getWAttr(fldSimples[i], "instr") ?? "";
    if (/\bTOC\b/i.test(instr)) return true;
  }
  const instrs = p.getElementsByTagNameNS(W_NS, "instrText");
  for (let i = 0; i < instrs.length; i++) {
    if (/\bTOC\b/i.test(instrs[i].textContent ?? "")) return true;
  }
  return false;
}

function isTocLikeLineOrField(p: Element, pStyleVal: string, rawText: string): boolean {
  if (/^toc\d*$/i.test(pStyleVal) || /daftar\s*isi/i.test(pStyleVal)) return true;
  if (paragraphHasTocField(p)) return true;
  const trimmed = rawText.replace(/\t+/g, " ").replace(/\s+/g, " ").trim();
  if (CAPTION_TOC_LEADER_RE.test(trimmed)) return true;
  if (rawText.includes("\t") && CAPTION_TOC_TAB_PAGE_RE.test(rawText.trim())) {
    return true;
  }
  return false;
}

function isLayoutOrCoverTable(tbl: Element, inCoverZone: boolean): boolean {
  if (inCoverZone) return true;
  const cells = findDirectChildren(tbl, "tr").flatMap((tr) =>
    findDirectChildren(tr, "tc")
  );
  if (cells.length === 0) return true;
  const combinedText = cells
    .map((tc) =>
      findDirectChildren(tc, "p")
        .map((p) => extractVisibleEditableText(p))
        .join(" ")
    )
    .join(" ")
    .replace(/\s+/g, " ")
    .trim();

  // Tabel 1 sel berisi gambar saja diperlakukan sebagai media frame, bukan tabel data
  if (cells.length <= 2 && elementHasMediaOrDrawing(tbl) && combinedText.length < 40) {
    return true;
  }

  const tblPr = findDirectChild(tbl, "tblPr");
  const tblBorders = tblPr ? findDirectChild(tblPr, "tblBorders") : null;
  let hasBorder = false;
  if (tblBorders) {
    for (const side of ["top", "bottom", "left", "right", "insideH", "insideV"]) {
      const bEl = findDirectChild(tblBorders, side);
      const val = (getWAttr(bEl, "val") ?? "").toLowerCase();
      if (val && val !== "none" && val !== "nil") {
        hasBorder = true;
        break;
      }
    }
  }
  if (
    !hasBorder &&
    /\b(?:mengetahui|disetujui|pembimbing|nip|nidn|ketua|dekan|tempat\s*,\s*tanggal)\b/i.test(
      combinedText
    )
  ) {
    return true;
  }
  return false;
}

function tableContainsMediaFrame(tbl: Element): boolean {
  const cells = findDirectChildren(tbl, "tr").flatMap((tr) =>
    findDirectChildren(tr, "tc")
  );
  return cells.length <= 2 && elementHasMediaOrDrawing(tbl);
}

interface ScannedBodySlot {
  kind: "p" | "tbl";
  el: Element;
  paragraphIndex?: number;
  rawText: string;
  trimmed: string;
  hasDrawing: boolean;
  hasSectPr: boolean;
  isEmptySpacer: boolean;
  isDataTable?: boolean;
  isMediaTable?: boolean;
  isHeading?: boolean;
  isCaptionCandidate?: boolean;
}

/**
 * Memindai seluruh caption Tabel/Gambar di `<w:body>` secara konsisten untuk audit dan renumbering,
 * sambil mengabaikan TOC, cover, daftar pustaka, blok kode monospace, serta kalimat prosa.
 */
export function scanDocumentCaptions(
  body: Element,
  styleCtx?: ResolvedStyleContext | null
): DetectedCaptionRecord[] {
  const children = Array.from(body.childNodes).filter(
    (node): node is Element =>
      node.nodeType === 1 &&
      (node as Element).namespaceURI === W_NS &&
      ((node as Element).localName === "p" || (node as Element).localName === "tbl")
  );

  const slots: ScannedBodySlot[] = [];
  const rawCandidates: Array<{
    slotIndex: number;
    paragraphIndex: number;
    el: Element;
    kind: "table" | "figure";
    rawLabel: string;
    number: string;
    title: string;
    fullText: string;
    chapterNum: number;
    appendixPrefix: string | null;
    numberStartOffset: number;
    numberEndOffset: number;
  }> = [];

  let pIdx = 0;
  let inTocBlock = false;
  let inBibZone = false;
  let seenRealContent = false;
  let activeChapterNum = 0;
  let activeAppendixPrefix: string | null = null;

  for (const el of children) {
    if (el.localName === "tbl") {
      const inCoverZone = !seenRealContent && !inTocBlock;
      slots.push({
        kind: "tbl",
        el,
        rawText: "",
        trimmed: "",
        hasDrawing: elementHasMediaOrDrawing(el),
        hasSectPr: false,
        isEmptySpacer: false,
        isDataTable: !isLayoutOrCoverTable(el, inCoverZone),
        isMediaTable: tableContainsMediaFrame(el),
      });
      continue;
    }

    const currentPIdx = pIdx++;
    const pPr = findDirectChild(el, "pPr");
    const pStyleVal =
      getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    const outlineLvl = getWAttr(
      pPr ? findDirectChild(pPr, "outlineLvl") : null,
      "val"
    );
    const hasSectPr = getParagraphLockFlags(el).hasSectPr;
    const rawText = extractVisibleEditableText(el);
    const trimmed = rawText.replace(/\t+/g, " ").replace(/\s+/g, " ").trim();
    const hasDrawing = elementHasMediaOrDrawing(el);
    const isEmptySpacer = trimmed.length === 0 && !hasDrawing;

    const tocLike = isTocLikeLineOrField(el, pStyleVal, rawText);
    const isChapterMatch = CAPTION_CHAPTER_HEADING_RE.exec(trimmed);
    const isAppendixMatch = CAPTION_APPENDIX_HEADING_RE.exec(trimmed);
    const hasHeadingProseBlock = /\b(?:ini|tersebut|membahas|menjelaskan|berisi|merupakan|menguraikan)\b/i.test(
      trimmed
    );
    const isExplicitH1 =
      /^heading\s*1$/i.test(pStyleVal) || outlineLvl === "0";
    const isFrontOrListHead =
      WORD_LIST_HEADING_RE.test(trimmed) ||
      CAPTION_FRONT_MATTER_HEADING_RE.test(trimmed);
    const isBibHeading = BIB_HEADING_RE.test(trimmed);

    const isHeading =
      !tocLike &&
      (isExplicitH1 ||
        isFrontOrListHead ||
        isBibHeading ||
        (Boolean(isChapterMatch || isAppendixMatch) &&
          trimmed.length <= 100 &&
          !hasHeadingProseBlock));

    if (WORD_LIST_HEADING_RE.test(trimmed)) {
      inTocBlock = true;
      seenRealContent = true;
    } else if (inTocBlock && !tocLike && trimmed.length > 0) {
      if (
        isHeading ||
        (trimmed.length > 140 && /[.!?]$/.test(trimmed) && !rawText.includes("\t"))
      ) {
        inTocBlock = false;
      }
    }

    if (isBibHeading && !tocLike) {
      inBibZone = true;
      seenRealContent = true;
    } else if (inBibZone && STOP_AFTER_BIB_RE.test(trimmed)) {
      inBibZone = false;
    }

    if (
      !inTocBlock &&
      !tocLike &&
      !inBibZone &&
      isChapterMatch &&
      (isExplicitH1 || (trimmed.length <= 100 && !hasHeadingProseBlock))
    ) {
      const parsedCh = parseChapterRomanOrArabic(isChapterMatch[1]);
      if (parsedCh > 0) activeChapterNum = parsedCh;
      activeAppendixPrefix = null;
      seenRealContent = true;
    } else if (
      !inTocBlock &&
      !tocLike &&
      !inBibZone &&
      isAppendixMatch &&
      (isExplicitH1 || (trimmed.length <= 100 && !hasHeadingProseBlock))
    ) {
      activeAppendixPrefix = isAppendixMatch[1].toUpperCase();
      seenRealContent = true;
    } else if (!isEmptySpacer && (isFrontOrListHead || trimmed.length > 120)) {
      seenRealContent = true;
    }

    const slotIdx = slots.length;
    let isCaptionCandidate = false;

    const isMonoCode =
      getParagraphDominantMonospaceFont(el, pPr, pStyleVal, styleCtx ?? undefined) !==
      null;
    const isExplicitCaptionStyle =
      /caption|keterangantabel|keterangangambar/i.test(pStyleVal);

    if (
      !inTocBlock &&
      !tocLike &&
      !inBibZone &&
      !isMonoCode &&
      trimmed.length > 0 &&
      (isExplicitCaptionStyle || trimmed.length <= 180)
    ) {
      const m = CAPTION_DETAIL_RE.exec(rawText);
      if (m) {
        const restAfterNum = m[4] ?? "";
        const proseVerbBlocked =
          !isExplicitCaptionStyle &&
          (CAPTION_PROSE_VERBS_RE.test(trimmed) ||
            CAPTION_NON_TITLE_PROSE_RE.test(restAfterNum) ||
            (!CAPTION_PATTERN_RE.test(trimmed) && restAfterNum.trim().length > 0));
        if (!proseVerbBlocked) {
          seenRealContent = true;
          isCaptionCandidate = true;
          const rawLabel = m[2];
          const number = m[3];
          const title = restAfterNum.replace(/^\s*[.:–—-]\s*/, "").trim();
          const kind: "table" | "figure" = /^(?:tabel|table)$/i.test(rawLabel)
            ? "table"
            : "figure";
          const numberStartOffset = m[1].length;
          const numberEndOffset = numberStartOffset + number.length;
          rawCandidates.push({
            slotIndex: slotIdx,
            paragraphIndex: currentPIdx,
            el,
            kind,
            rawLabel,
            number,
            title,
            fullText: trimmed,
            chapterNum: activeChapterNum,
            appendixPrefix: activeAppendixPrefix,
            numberStartOffset,
            numberEndOffset,
          });
        }
      }
    }

    slots.push({
      kind: "p",
      el,
      paragraphIndex: currentPIdx,
      rawText,
      trimmed,
      hasDrawing,
      hasSectPr,
      isEmptySpacer,
      isHeading,
      isCaptionCandidate,
    });

    if (hasSectPr) {
      inTocBlock = false;
    }
  }

  const findAdjacentSlot = (
    fromIdx: number,
    direction: -1 | 1,
    allowSingleShortTitleLine: boolean
  ): ScannedBodySlot | null => {
    let skippedTitle = false;
    let idx = fromIdx + direction;
    while (idx >= 0 && idx < slots.length) {
      const s = slots[idx];
      if (s.kind === "p" && s.isEmptySpacer) {
        if (s.hasSectPr) return null;
        idx += direction;
        continue;
      }
      if (
        direction === 1 &&
        allowSingleShortTitleLine &&
        !skippedTitle &&
        s.kind === "p" &&
        !s.hasDrawing &&
        !s.isHeading &&
        !s.isCaptionCandidate &&
        s.trimmed.length > 0 &&
        s.trimmed.length <= 140 &&
        !/[.!?]$/.test(s.trimmed)
      ) {
        skippedTitle = true;
        if (s.hasSectPr) return null;
        idx += direction;
        continue;
      }
      return s;
    }
    return null;
  };

  return rawCandidates.map((cand) => {
    const selfSlot = slots[cand.slotIndex];
    let position: DetectedCaptionRecord["position"] = "unpaired";

    if (cand.kind === "table") {
      const nextSlot = selfSlot.hasSectPr
        ? null
        : findAdjacentSlot(cand.slotIndex, 1, cand.title.length === 0);
      const prevSlot = findAdjacentSlot(cand.slotIndex, -1, false);
      if (nextSlot?.kind === "tbl" && nextSlot.isDataTable) {
        position = "above";
      } else if (prevSlot?.kind === "tbl" && prevSlot.isDataTable) {
        position = "below";
      }
    } else {
      const prevSlot = findAdjacentSlot(cand.slotIndex, -1, false);
      const nextSlot = selfSlot.hasSectPr
        ? null
        : findAdjacentSlot(cand.slotIndex, 1, cand.title.length === 0);
      const prevIsMedia = Boolean(
        (prevSlot?.kind === "p" && prevSlot.hasDrawing) ||
          (prevSlot?.kind === "tbl" && prevSlot.isMediaTable)
      );
      const nextIsMedia = Boolean(
        (nextSlot?.kind === "p" && nextSlot.hasDrawing) ||
          (nextSlot?.kind === "tbl" && nextSlot.isMediaTable)
      );
      if (prevIsMedia || selfSlot.hasDrawing) {
        position = "below";
      } else if (nextIsMedia) {
        position = "above";
      }
    }

    return {
      paragraphIndex: cand.paragraphIndex,
      kind: cand.kind,
      rawLabel: cand.rawLabel,
      number: cand.number,
      title: cand.title,
      fullText: cand.fullText,
      chapterNum: cand.chapterNum,
      appendixPrefix: cand.appendixPrefix,
      position,
      el: cand.el,
      numberStartOffset: cand.numberStartOffset,
      numberEndOffset: cand.numberEndOffset,
    };
  });
}

export async function scanBodyCaptions(
  docxBlob: Blob
): Promise<DetectedCaptionRecord[]> {
  const { body, styleCtx } = await loadDocumentPackage(docxBlob);
  return scanDocumentCaptions(body, styleCtx);
}

interface EditableTextNodeSegment {
  offset: number;
  length: number;
  tEl: Element | null;
}

function collectEditableTextSegments(p: Element): EditableTextNodeSegment[] {
  const segments: EditableTextNodeSegment[] = [];
  let cursor = 0;

  const walk = (node: Node) => {
    if (node.nodeType !== 1) return;
    const el = node as Element;
    const ln = el.localName;
    if (SKIPPED_TEXT_CONTAINERS.has(ln)) return;

    if (el.namespaceURI === W_NS) {
      if (ln === "t") {
        const text = el.textContent ?? "";
        segments.push({ offset: cursor, length: text.length, tEl: el });
        cursor += text.length;
        return;
      }
      if (ln === "br" || ln === "cr" || ln === "tab" || ln === "noBreakHyphen") {
        segments.push({ offset: cursor, length: 1, tEl: null });
        cursor += 1;
        return;
      }
    }

    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i]);
    }
  };

  for (let i = 0; i < p.childNodes.length; i++) {
    walk(p.childNodes[i]);
  }
  return segments;
}

function rewriteNumberSpanInParagraphRuns(
  p: Element,
  startOffset: number,
  endOffset: number,
  replacement: string
): boolean {
  const segments = collectEditableTextSegments(p);
  const overlapping = segments.filter(
    (seg) => seg.offset < endOffset && seg.offset + seg.length > startOffset
  );
  if (overlapping.length === 0 || overlapping.some((seg) => seg.tEl === null)) {
    return false;
  }

  for (let i = 0; i < overlapping.length; i++) {
    const seg = overlapping[i];
    const tEl = seg.tEl!;
    const raw = tEl.textContent ?? "";
    const localStart = Math.max(0, startOffset - seg.offset);
    const localEnd = Math.min(seg.length, endOffset - seg.offset);
    const nextVal =
      i === 0
        ? `${raw.slice(0, localStart)}${replacement}${raw.slice(localEnd)}`
        : `${raw.slice(0, localStart)}${raw.slice(localEnd)}`;
    tEl.textContent = nextVal;
    if (/^\s|\s$/.test(nextVal)) {
      tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
    }
  }
  return true;
}

function escapeCaptionNumberRegExp(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

function replaceCrossReferencesInParagraph(
  p: Element,
  refRe: RegExp,
  oldToNewByKind: Record<"table" | "figure", Map<string, string>>
): number {
  const segments = collectEditableTextSegments(p);
  if (segments.length === 0) return 0;

  const stream = segments
    .map((seg) => (seg.tEl ? (seg.tEl.textContent ?? "") : "\u0000"))
    .join("");
  refRe.lastIndex = 0;

  const pendingMatches: Array<{ start: number; end: number; newNumber: string }> = [];
  let m: RegExpExecArray | null;
  while ((m = refRe.exec(stream)) !== null) {
    const whole = m[1];
    const parts = /^((?:Tabel|Table|Gambar|Figure|Fig\.?)\s+)(.+)$/i.exec(whole);
    if (!parts) continue;
    const prefix = parts[1];
    const oldNum = parts[2];
    const kind: "table" | "figure" = /^(?:tabel|table)/i.test(prefix)
      ? "table"
      : "figure";
    const map = oldToNewByKind[kind];
    const newNumber = map.get(oldNum) ?? map.get(oldNum.toUpperCase());
    if (!newNumber || newNumber === oldNum) continue;
    const start = m.index + prefix.length;
    const end = start + oldNum.length;
    pendingMatches.push({ start, end, newNumber });
  }

  let updatedRefs = 0;
  for (let i = pendingMatches.length - 1; i >= 0; i--) {
    const item = pendingMatches[i];
    if (rewriteNumberSpanInParagraphRuns(p, item.start, item.end, item.newNumber)) {
      updatedRefs++;
    }
  }
  return updatedRefs;
}

function syncCaptionCrossReferencesInBody(
  body: Element,
  styleCtx: ResolvedStyleContext | null | undefined,
  captionElSet: Set<Element>,
  oldToNewByKind: Record<"table" | "figure", Map<string, string>>
): number {
  const tableKeys = Array.from(oldToNewByKind.table.keys()).sort(
    (a, b) => b.length - a.length
  );
  const figureKeys = Array.from(oldToNewByKind.figure.keys()).sort(
    (a, b) => b.length - a.length
  );
  if (tableKeys.length === 0 && figureKeys.length === 0) return 0;

  const labelBranches: string[] = [];
  if (tableKeys.length > 0) {
    labelBranches.push(
      `(?:Tabel|Table)\\s+(?:${tableKeys.map(escapeCaptionNumberRegExp).join("|")})`
    );
  }
  if (figureKeys.length > 0) {
    labelBranches.push(
      `(?:Gambar|Figure|Fig\\.?)\\s+(?:${figureKeys.map(escapeCaptionNumberRegExp).join("|")})`
    );
  }
  const refRe = new RegExp(
    `(?<![A-Za-z0-9.])((?:${labelBranches.join("|")}))(?![0-9A-Za-z]|\\.[0-9])`,
    "gi"
  );

  const children = Array.from(body.childNodes).filter(
    (node): node is Element =>
      node.nodeType === 1 &&
      (node as Element).namespaceURI === W_NS &&
      ((node as Element).localName === "p" || (node as Element).localName === "tbl")
  );

  let inTocBlock = false;
  let inBibZone = false;
  let seenRealContent = false;
  let updatedReferencesCount = 0;

  for (const el of children) {
    if (el.localName === "tbl") {
      const inCoverZone = !seenRealContent && !inTocBlock;
      if (inCoverZone || inTocBlock) continue;
      for (const tr of findDirectChildren(el, "tr")) {
        for (const tc of findDirectChildren(tr, "tc")) {
          for (const cp of findDirectChildren(tc, "p")) {
            if (captionElSet.has(cp)) continue;
            const cPPr = findDirectChild(cp, "pPr");
            const cStyleVal =
              getWAttr(cPPr ? findDirectChild(cPPr, "pStyle") : null, "val") ?? "";
            const cRawText = extractVisibleEditableText(cp);
            const cTrimmed = cRawText.replace(/\s+/g, " ").trim();
            if (!cTrimmed) continue;
            if (isTocLikeLineOrField(cp, cStyleVal, cRawText)) continue;
            if (
              getParagraphDominantMonospaceFont(cp, cPPr, cStyleVal, styleCtx ?? undefined) !==
                null ||
              isStandaloneCodeOrSqlText(cTrimmed)
            ) {
              continue;
            }
            updatedReferencesCount += replaceCrossReferencesInParagraph(
              cp,
              refRe,
              oldToNewByKind
            );
          }
        }
      }
      continue;
    }

    const pPr = findDirectChild(el, "pPr");
    const pStyleVal =
      getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    const outlineLvl = getWAttr(pPr ? findDirectChild(pPr, "outlineLvl") : null, "val");
    const rawText = extractVisibleEditableText(el);
    const trimmed = rawText.replace(/\t+/g, " ").replace(/\s+/g, " ").trim();
    const tocLike = isTocLikeLineOrField(el, pStyleVal, rawText);
    const isChapterMatch = CAPTION_CHAPTER_HEADING_RE.exec(trimmed);
    const isAppendixMatch = CAPTION_APPENDIX_HEADING_RE.exec(trimmed);
    const hasHeadingProseBlock =
      /\b(?:ini|tersebut|membahas|menjelaskan|berisi|merupakan|menguraikan)\b/i.test(
        trimmed
      );
    const isExplicitH1 = /^heading\s*1$/i.test(pStyleVal) || outlineLvl === "0";
    const isFrontOrListHead =
      WORD_LIST_HEADING_RE.test(trimmed) || CAPTION_FRONT_MATTER_HEADING_RE.test(trimmed);
    const isBibHeading = BIB_HEADING_RE.test(trimmed);
    const isHeading =
      !tocLike &&
      (isExplicitH1 ||
        isFrontOrListHead ||
        isBibHeading ||
        (Boolean(isChapterMatch || isAppendixMatch) &&
          trimmed.length <= 100 &&
          !hasHeadingProseBlock));

    if (WORD_LIST_HEADING_RE.test(trimmed)) {
      inTocBlock = true;
      seenRealContent = true;
    } else if (inTocBlock && !tocLike && trimmed.length > 0) {
      if (
        isHeading ||
        (trimmed.length > 140 && /[.!?]$/.test(trimmed) && !rawText.includes("\t"))
      ) {
        inTocBlock = false;
      }
    }

    if (isBibHeading && !tocLike) {
      inBibZone = true;
      seenRealContent = true;
    } else if (inBibZone && STOP_AFTER_BIB_RE.test(trimmed)) {
      inBibZone = false;
    }

    if (trimmed.length > 120 || isFrontOrListHead || isHeading) {
      seenRealContent = true;
    }

    const { hasSectPr } = getParagraphLockFlags(el);
    const skipPara =
      captionElSet.has(el) ||
      !trimmed ||
      inTocBlock ||
      tocLike ||
      inBibZone ||
      isHeading ||
      getParagraphDominantMonospaceFont(el, pPr, pStyleVal, styleCtx ?? undefined) !==
        null ||
      isStandaloneCodeOrSqlText(trimmed);

    if (!skipPara) {
      updatedReferencesCount += replaceCrossReferencesInParagraph(
        el,
        refRe,
        oldToNewByKind
      );
    }

    if (hasSectPr) {
      inTocBlock = false;
    }
  }

  return updatedReferencesCount;
}

/**
 * Mengurutkan ulang nomor caption Tabel dan Gambar secara otomatis (berurutan 1, 2, 3 atau per-bab 1.1, 2.1, Lampiran A.1)
 * langsung pada run `<w:t>` caption serta menyinkronkan referensi silang prosa/tabel dalam satu kali sapuan aman.
 */
export async function renumberCaptions(
  docxBlob: Blob,
  mode: "sequential" | "per-chapter"
): Promise<{ blob: Blob; updatedCount: number; updatedReferencesCount: number }> {
  const { zip, doc, body, styleCtx } = await loadDocumentPackage(docxBlob);
  const captions = scanDocumentCaptions(body, styleCtx);
  if (captions.length === 0) {
    return { blob: docxBlob, updatedCount: 0, updatedReferencesCount: 0 };
  }

  let seqTable = 0;
  let seqFigure = 0;
  const perChapterCount: Record<"table" | "figure", Map<number, number>> = {
    table: new Map(),
    figure: new Map(),
  };
  const perAppendixCount: Record<"table" | "figure", Map<string, number>> = {
    table: new Map(),
    figure: new Map(),
  };
  const oldToNewByKind: Record<"table" | "figure", Map<string, string>> = {
    table: new Map(),
    figure: new Map(),
  };
  const captionElSet = new Set<Element>(captions.map((c) => c.el));

  let updatedCount = 0;

  for (const cap of captions) {
    let targetNumber: string;
    if (mode === "sequential") {
      if (cap.kind === "table") {
        targetNumber = String(++seqTable);
      } else {
        targetNumber = String(++seqFigure);
      }
    } else if (cap.appendixPrefix) {
      const appMap = perAppendixCount[cap.kind];
      const nextItem = (appMap.get(cap.appendixPrefix) ?? 0) + 1;
      appMap.set(cap.appendixPrefix, nextItem);
      targetNumber = `${cap.appendixPrefix}.${nextItem}`;
    } else {
      const ch = cap.chapterNum > 0 ? cap.chapterNum : 0;
      const map = perChapterCount[cap.kind];
      const nextItem = (map.get(ch) ?? 0) + 1;
      map.set(ch, nextItem);
      targetNumber = ch > 0 ? `${ch}.${nextItem}` : String(nextItem);
    }

    if (cap.number !== targetNumber) {
      const ok = rewriteNumberSpanInParagraphRuns(
        cap.el,
        cap.numberStartOffset,
        cap.numberEndOffset,
        targetNumber
      );
      if (ok) {
        updatedCount++;
        if (!oldToNewByKind[cap.kind].has(cap.number)) {
          oldToNewByKind[cap.kind].set(cap.number, targetNumber);
        }
      }
    }
  }

  const updatedReferencesCount =
    updatedCount > 0
      ? syncCaptionCrossReferencesInBody(body, styleCtx, captionElSet, oldToNewByKind)
      : 0;

  if (updatedCount === 0 && updatedReferencesCount === 0) {
    return { blob: docxBlob, updatedCount: 0, updatedReferencesCount: 0 };
  }

  const serializer = new XMLSerializer();
  zip.file("word/document.xml", serializer.serializeToString(doc), {
    createFolders: false,
  });

  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || name.endsWith("/")) {
      delete zip.files[name];
    }
  }

  const outBlob = await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  return { blob: outBlob, updatedCount, updatedReferencesCount };
}

interface WordListSectionCandidate {
  canonicalName: "DAFTAR ISI" | "DAFTAR TABEL" | "DAFTAR GAMBAR";
  instr: string;
  headingEl: Element;
  entryParagraphs: Element[];
  hasExistingField: boolean;
}

function resolveWordListKind(
  trimmedHeading: string,
  preferEnglishTableLabel: boolean,
  preferEnglishFigureLabel: boolean
): { canonicalName: WordListSectionCandidate["canonicalName"]; instr: string } | null {
  if (/^(?:DAFTAR\s+ISI|TABLE\s+OF\s+CONTENTS)\s*:?\s*$/i.test(trimmedHeading)) {
    return {
      canonicalName: "DAFTAR ISI",
      instr: ' TOC \\o "1-3" \\h \\z \\u ',
    };
  }
  if (/^(?:DAFTAR\s+TABEL|LIST\s+OF\s+TABLES)\s*:?\s*$/i.test(trimmedHeading)) {
    const label =
      /^LIST\s+OF\s+TABLES/i.test(trimmedHeading) || preferEnglishTableLabel
        ? "Table"
        : "Tabel";
    return {
      canonicalName: "DAFTAR TABEL",
      instr: ` TOC \\h \\z \\c "${label}" `,
    };
  }
  if (/^(?:DAFTAR\s+GAMBAR|LIST\s+OF\s+FIGURES)\s*:?\s*$/i.test(trimmedHeading)) {
    const label =
      /^LIST\s+OF\s+FIGURES/i.test(trimmedHeading) || preferEnglishFigureLabel
        ? "Figure"
        : "Gambar";
    return {
      canonicalName: "DAFTAR GAMBAR",
      instr: ` TOC \\h \\z \\c "${label}" `,
    };
  }
  return null;
}

function collectWordListSections(
  body: Element,
  styleCtx?: ResolvedStyleContext | null
): WordListSectionCandidate[] {
  const captions = scanDocumentCaptions(body, styleCtx);
  let enTableCount = 0;
  let idTableCount = 0;
  let enFigureCount = 0;
  let idFigureCount = 0;
  for (const cap of captions) {
    if (cap.kind === "table") {
      if (/^table$/i.test(cap.rawLabel)) enTableCount++;
      else idTableCount++;
    } else if (/^(?:figure|fig\.?)$/i.test(cap.rawLabel)) {
      enFigureCount++;
    } else {
      idFigureCount++;
    }
  }
  const preferEnglishTableLabel = enTableCount > idTableCount;
  const preferEnglishFigureLabel = enFigureCount > idFigureCount;

  const children = Array.from(body.childNodes).filter(
    (node): node is Element =>
      node.nodeType === 1 &&
      (node as Element).namespaceURI === W_NS &&
      ((node as Element).localName === "p" || (node as Element).localName === "tbl")
  );

  const results: WordListSectionCandidate[] = [];

  for (let i = 0; i < children.length; i++) {
    const el = children[i];
    if (el.localName !== "p") continue;
    const rawHeading = extractVisibleEditableText(el);
    const trimmedHeading = rawHeading.replace(/\t+/g, " ").replace(/\s+/g, " ").trim();
    const listSpec = resolveWordListKind(
      trimmedHeading,
      preferEnglishTableLabel,
      preferEnglishFigureLabel
    );
    if (!listSpec) continue;

    // Jika heading daftar sendiri memiliki <w:sectPr>, isinya bukan berada di section ini
    if (getParagraphLockFlags(el).hasSectPr) continue;

    const candidateParagraphs: Element[] = [];
    let hasExistingField = false;

    for (let j = i + 1; j < children.length; j++) {
      const item = children[j];
      if (item.localName !== "p") break;

      const pPr = findDirectChild(item, "pPr");
      const pStyleVal =
        getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
      const outlineLvl = getWAttr(
        pPr ? findDirectChild(pPr, "outlineLvl") : null,
        "val"
      );
      const hasSectPr = getParagraphLockFlags(item).hasSectPr;
      const itemRaw = extractVisibleEditableText(item);
      const itemTrim = itemRaw.replace(/\t+/g, " ").replace(/\s+/g, " ").trim();

      if (paragraphHasTocField(item)) {
        hasExistingField = true;
      }

      const looksLikeEntry =
        /^toc\d*$/i.test(pStyleVal) ||
        /daftar\s*isi/i.test(pStyleVal) ||
        CAPTION_TOC_LEADER_RE.test(itemTrim) ||
        (itemRaw.includes("\t") && CAPTION_TOC_TAB_PAGE_RE.test(itemRaw.trim()));

      const isSectionBoundaryHeading =
        !looksLikeEntry &&
        itemTrim.length > 0 &&
        (/^heading\s*1$/i.test(pStyleVal) ||
          outlineLvl === "0" ||
          WORD_LIST_HEADING_RE.test(itemTrim) ||
          CAPTION_FRONT_MATTER_HEADING_RE.test(itemTrim) ||
          BIB_HEADING_RE.test(itemTrim) ||
          CAPTION_CHAPTER_HEADING_RE.test(itemTrim) ||
          (itemTrim.length > 140 && /[.!?]$/.test(itemTrim) && !itemRaw.includes("\t")));

      if (isSectionBoundaryHeading) {
        break;
      }

      if (itemTrim.length === 0) {
        if (hasSectPr) break;
        continue;
      }

      candidateParagraphs.push(item);
      if (hasSectPr) break;
    }

    if (candidateParagraphs.length > 0) {
      results.push({
        canonicalName: listSpec.canonicalName,
        instr: listSpec.instr,
        headingEl: el,
        entryParagraphs: candidateParagraphs,
        hasExistingField,
      });
    }
  }

  return results;
}

/**
 * Mendeteksi bagian Daftar Isi / Daftar Tabel / Daftar Gambar yang masih statis vs sudah berbentuk Word Field.
 */
export async function detectStaticWordLists(docxBlob: Blob): Promise<{
  staticSections: string[];
  fieldSections: string[];
}> {
  const { body, styleCtx } = await loadDocumentPackage(docxBlob);
  const candidates = collectWordListSections(body, styleCtx);
  const staticSections: string[] = [];
  const fieldSections: string[] = [];

  for (const cand of candidates) {
    if (cand.hasExistingField) {
      if (!fieldSections.includes(cand.canonicalName)) {
        fieldSections.push(cand.canonicalName);
      }
    } else if (!staticSections.includes(cand.canonicalName)) {
      staticSections.push(cand.canonicalName);
    }
  }

  return { staticSections, fieldSections };
}

function buildFieldMarkerRun(
  doc: Document,
  rPrTemplate: Element | null,
  childNode: Element
): Element {
  const r = doc.createElementNS(W_NS, "w:r");
  if (rPrTemplate) {
    r.appendChild(rPrTemplate.cloneNode(true));
  }
  r.appendChild(childNode);
  return r;
}

function applyTocSelfHeadingRule(
  doc: Document,
  headingEl: Element,
  includeSelfHeading: boolean,
  styleCtx: ResolvedStyleContext | null,
  rule?: FormatRule
): void {
  const pPr = getOrCreateFirstChild(doc, headingEl, "pPr");
  const curStyleVal = getWAttr(findDirectChild(pPr, "pStyle"), "val") ?? "";

  if (includeSelfHeading) {
    if (/^heading\s*1$/i.test(curStyleVal) || curStyleVal === "") {
      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading1");
    }
    const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
    setWAttr(ol, "val", "0");
    sortChildrenBySequence(pPr, PPR_SEQUENCE);
    return;
  }

  // Non-Kampus / Internasional: jangan cantumkan "DAFTAR ISI" / "Table of Contents" di dalam TOC sendiri,
  // namun tetap pertahankan seluruh styling visual H1 secara eksplisit.
  const sourceStyleId = curStyleVal || "Heading1";
  const runs = findDirectChildren(headingEl, "r");
  const firstRunRPr = runs.map((r) => findDirectChild(r, "rPr")).find(Boolean) ?? null;
  const pRPr = findDirectChild(pPr, "rPr");

  const readFont = (rPrEl: Element | null): string | undefined => {
    const rf = rPrEl ? findDirectChild(rPrEl, "rFonts") : null;
    return (
      (rf ? getWAttr(rf, "ascii") ?? getWAttr(rf, "hAnsi") : null) ?? undefined
    );
  };
  const readSizeHalfPt = (rPrEl: Element | null): number | undefined => {
    const sz = rPrEl ? findDirectChild(rPrEl, "sz") : null;
    const raw = sz ? Number(getWAttr(sz, "val") ?? 0) : 0;
    return raw > 0 ? raw : undefined;
  };
  const readColor = (rPrEl: Element | null): string | undefined => {
    const col = rPrEl ? findDirectChild(rPrEl, "color") : null;
    const raw = col ? getWAttr(col, "val") : null;
    return raw && raw.toLowerCase() !== "auto" ? raw : undefined;
  };
  const readBool = (rPrEl: Element | null, tag: "b" | "caps"): boolean | undefined => {
    const el = rPrEl ? findDirectChild(rPrEl, tag) : null;
    if (!el) return undefined;
    const val = (getWAttr(el, "val") ?? "").toLowerCase();
    return val !== "0" && val !== "false" && val !== "off";
  };

  const font =
    readFont(firstRunRPr) ??
    readFont(pRPr) ??
    (styleCtx ? resolveStyleProp(styleCtx, sourceStyleId, "font") : undefined) ??
    rule?.fontFamily ??
    "Times New Roman";

  const stylePt = styleCtx
    ? resolveStyleProp(styleCtx, sourceStyleId, "sizePt")
    : undefined;
  const sizeHalfPt =
    readSizeHalfPt(firstRunRPr) ??
    readSizeHalfPt(pRPr) ??
    (stylePt !== undefined
      ? Math.round(stylePt * 2)
      : Math.round((rule?.headings.h1Pt ?? rule?.fontSizePt ?? 12) * 2));

  const bold =
    readBool(firstRunRPr, "b") ??
    readBool(pRPr, "b") ??
    (styleCtx ? resolveStyleProp(styleCtx, sourceStyleId, "bold") : undefined) ??
    rule?.headings.h1Bold ??
    true;

  const color =
    readColor(firstRunRPr) ??
    readColor(pRPr) ??
    (styleCtx ? resolveStyleProp(styleCtx, sourceStyleId, "color") : undefined) ??
    rule?.headings.h1Color ??
    "000000";

  const caps =
    readBool(firstRunRPr, "caps") ??
    readBool(pRPr, "caps") ??
    rule?.headings.h1Uppercase;

  if (!findDirectChild(pPr, "jc")) {
    const styleJc = styleCtx
      ? resolveStyleProp(styleCtx, sourceStyleId, "jc")
      : undefined;
    const resolvedAlign = normalizeParagraphAlign(
      styleJc ?? (rule?.headings.h1Center ? "center" : "left")
    );
    setAlignment(doc, pPr, resolvedAlign);
  }

  if (!findDirectChild(pPr, "spacing")) {
    const styleLine = styleCtx
      ? resolveStyleProp(styleCtx, sourceStyleId, "lineSpacing")
      : undefined;
    const styleAfter = styleCtx
      ? resolveStyleProp(styleCtx, sourceStyleId, "spaceAfterPt")
      : undefined;
    const styleBefore = styleCtx
      ? resolveStyleProp(styleCtx, sourceStyleId, "spaceBeforePt")
      : undefined;
    const lineTwip = Math.round((styleLine ?? rule?.lineSpacing ?? 1.5) * 240);
    const beforeTwip = Math.round((styleBefore ?? 0) * 20);
    const afterTwip = Math.round(
      (styleAfter ?? (rule?.spaceAfterPt === 0 ? 0 : 8)) * 20
    );
    setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
  }

  setIndent(doc, pPr, { left: 0, firstLine: 0 });
  getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);

  applyRunFormatting(doc, headingEl, {
    font,
    sizeHalfPt,
    color,
    bold,
    ...(caps !== undefined ? { caps } : {}),
  });

  clearHeadingStyle(pPr);
  sortChildrenBySequence(pPr, PPR_SEQUENCE);
}

/**
 * Mengonversi entri statis pada DAFTAR ISI (dan opsional DAFTAR TABEL / DAFTAR GAMBAR)
 * menjadi Word Complex Field (`TOC ...`) lengkap dengan `w:dirty="true"` dan `<w:updateFields w:val="true"/>`,
 * sambil mempertahankan `<w:sectPr>` serta teks pratinjau di antara `separate` dan `end`.
 */
export async function convertStaticListsToWordFields(
  docxBlob: Blob,
  options?: { includeTables?: boolean; includeFigures?: boolean; rule?: FormatRule }
): Promise<{ blob: Blob; convertedSections: string[] }> {
  const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new Error("Struktur XML pada word/document.xml rusak atau tidak valid.");
  }

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    throw new Error("Struktur <w:body> tidak ditemukan pada word/document.xml.");
  }

  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  const themeFile = zip.file("word/theme/theme1.xml");
  const themeDoc = themeFile
    ? parser.parseFromString(await themeFile.async("text"), "application/xml")
    : null;
  const styleCtx = stylesDoc ? parseStylesContext(stylesDoc, themeDoc) : null;

  const includeTables = options?.includeTables !== false;
  const includeFigures = options?.includeFigures !== false;
  const rule = options?.rule;
  const includeSelfHeading =
    rule?.toc?.includeSelfHeading ??
    (rule?.badge === "Kampus" || rule?.pageNumbering?.mode === "kampus");

  const candidates = collectWordListSections(body, styleCtx);
  const convertedSections: string[] = [];

  for (const cand of candidates) {
    if (cand.hasExistingField) continue;
    if (cand.canonicalName === "DAFTAR TABEL" && !includeTables) continue;
    if (cand.canonicalName === "DAFTAR GAMBAR" && !includeFigures) continue;

    if (cand.canonicalName === "DAFTAR ISI") {
      applyTocSelfHeadingRule(
        doc,
        cand.headingEl,
        includeSelfHeading,
        styleCtx,
        rule
      );
    }

    const firstP = cand.entryParagraphs[0];
    const lastP = cand.entryParagraphs[cand.entryParagraphs.length - 1];
    const rPrFirst = findFirstVisibleRunRPr(firstP);
    const rPrLast = findFirstVisibleRunRPr(lastP);

    const beginFc = doc.createElementNS(W_NS, "w:fldChar");
    setWAttr(beginFc, "fldCharType", "begin");
    setWAttr(beginFc, "dirty", "true");
    const beginRun = buildFieldMarkerRun(doc, rPrFirst, beginFc);

    const instrEl = doc.createElementNS(W_NS, "w:instrText");
    instrEl.setAttributeNS(XML_NS, "xml:space", "preserve");
    instrEl.textContent = cand.instr;
    const instrRun = buildFieldMarkerRun(doc, rPrFirst, instrEl);

    const sepFc = doc.createElementNS(W_NS, "w:fldChar");
    setWAttr(sepFc, "fldCharType", "separate");
    const sepRun = buildFieldMarkerRun(doc, rPrFirst, sepFc);

    // Sisipkan begin + instrText + separate tepat setelah <w:pPr> pada paragraf entri pertama
    const firstPPr = findDirectChild(firstP, "pPr");
    const insertRef = firstPPr ? firstPPr.nextSibling : firstP.firstChild;
    firstP.insertBefore(beginRun, insertRef);
    firstP.insertBefore(instrRun, insertRef);
    firstP.insertBefore(sepRun, insertRef);

    const endFc = doc.createElementNS(W_NS, "w:fldChar");
    setWAttr(endFc, "fldCharType", "end");
    const endRun = buildFieldMarkerRun(doc, rPrLast, endFc);

    // Sisipkan end tepat sebelum <w:bookmarkEnd> penutup jika ada (dan setelah semua <w:r> entri terakhir)
    const trailingBookmarkEnd = findDirectChild(lastP, "bookmarkEnd");
    if (trailingBookmarkEnd) {
      lastP.insertBefore(endRun, trailingBookmarkEnd);
    } else {
      lastP.appendChild(endRun);
    }

    convertedSections.push(cand.canonicalName);
  }

  if (convertedSections.length === 0) {
    return { blob: docxBlob, convertedSections: [] };
  }

  const serializer = new XMLSerializer();
  zip.file("word/document.xml", serializer.serializeToString(doc), {
    createFolders: false,
  });

  await ensureSettingsUpdateFields(zip, parser, serializer);

  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || name.endsWith("/")) {
      delete zip.files[name];
    }
  }

  const outBlob = await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });

  return { blob: outBlob, convertedSections };
}

export interface ScannableDocxBlock {
  index: number;
  surgicalParagraphIndex: number | null;
  text: string;
  align: ParagraphAlign;
  currentRole?: ParagraphRole;
  isTableCell: boolean;
  editable: boolean;
}

/**
 * Menginspeksi seluruh paragraf utama (<w:body>/<w:p>) DAN sel tabel naratif
 * secara berurutan untuk pemindaian kemiripan & deteksi AI (tanpa mengubah
 * indeks surgical editing paragraf utama).
 */
export async function inspectScannableDocxBlocks(
  docxBlob: Blob
): Promise<ScannableDocxBlock[]> {
  const { body, styleCtx } = await loadDocumentPackage(docxBlob);
  const blocks: ScannableDocxBlock[] = [];
  let scanIdx = 0;
  let directPIdx = 0;

  const collectTableCellParagraphs = (tblEl: Element) => {
    const walkTbl = (node: Node) => {
      if (node.nodeType !== 1) return;
      const el = node as Element;
      if (el.namespaceURI === W_NS && el.localName === "tc") {
        for (let i = 0; i < el.childNodes.length; i++) {
          const ch = el.childNodes[i];
          if (ch.nodeType !== 1) continue;
          const cel = ch as Element;
          if (cel.namespaceURI === W_NS && cel.localName === "p") {
            const text = extractVisibleEditableText(cel);
            const align = resolveParagraphAlign(cel, styleCtx);
            const currentRole = resolveCurrentRole(cel, text, align);
            blocks.push({
              index: scanIdx++,
              surgicalParagraphIndex: null,
              text,
              align,
              ...(currentRole ? { currentRole } : {}),
              isTableCell: true,
              editable: false,
            });
          } else if (cel.namespaceURI === W_NS && cel.localName === "tbl") {
            collectTableCellParagraphs(cel);
          }
        }
        return;
      }
      for (let i = 0; i < el.childNodes.length; i++) {
        walkTbl(el.childNodes[i]);
      }
    };
    for (let i = 0; i < tblEl.childNodes.length; i++) {
      walkTbl(tblEl.childNodes[i]);
    }
  };

  for (let i = 0; i < body.childNodes.length; i++) {
    const ch = body.childNodes[i];
    if (ch.nodeType !== 1) continue;
    const el = ch as Element;
    if (el.namespaceURI !== W_NS) continue;
    if (el.localName === "p") {
      const idx = directPIdx++;
      const editable = getParagraphLockReason(el) === undefined;
      const text = extractVisibleEditableText(el);
      const align = resolveParagraphAlign(el, styleCtx);
      const currentRole = resolveCurrentRole(el, text, align);
      blocks.push({
        index: scanIdx++,
        surgicalParagraphIndex: idx,
        text,
        align,
        ...(currentRole ? { currentRole } : {}),
        isTableCell: false,
        editable,
      });
    } else if (el.localName === "tbl") {
      collectTableCellParagraphs(el);
    }
  }

  return blocks;
}
