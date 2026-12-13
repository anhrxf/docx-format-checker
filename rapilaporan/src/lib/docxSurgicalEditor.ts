import JSZip from "jszip";
import type { FormatRule } from "@/types/format";
import {
  BIB_HEADING_RE,
  STOP_AFTER_BIB_RE,
  parseBibliographyEntry,
  type BibEntryParsed,
} from "./docxClassifier";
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
