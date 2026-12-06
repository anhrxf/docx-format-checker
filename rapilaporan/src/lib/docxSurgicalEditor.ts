import JSZip from "jszip";
import {
  M_NS,
  W_NS,
  XML_NS,
  findDirectChild,
  findDirectChildren,
  getOrCreateFirstChild,
  getWAttr,
  parseStylesContext,
  resolveStyleProp,
  setAlignment,
  type ResolvedStyleContext,
} from "./ooxml";

export type ParagraphAlign = "left" | "center" | "right" | "both";

export interface SurgicalEdit {
  paragraphIndex: number;
  action: "replace-text" | "delete" | "set-align";
  text?: string;
  align?: ParagraphAlign;
}

export interface EditableParagraphMeta {
  paragraphIndex: number;
  text: string;
  align: ParagraphAlign;
  editable: boolean;
  deletable: boolean;
  lockReason?: string;
}

const VALID_ALIGNS = new Set<ParagraphAlign>(["left", "center", "right", "both"]);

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

function getParagraphLockReason(p: Element): string | undefined {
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
    return {
      paragraphIndex,
      text: extractVisibleEditableText(p),
      align: resolveParagraphAlign(p, styleCtx),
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
  edit: SurgicalEdit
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
  const lockReason = getParagraphLockReason(targetP);
  if (lockReason) {
    throw new Error(
      `Paragraf tidak dapat diubah karena dilindungi (${lockReason}).`
    );
  }

  if (edit.action === "delete") {
    body.removeChild(targetP);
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
