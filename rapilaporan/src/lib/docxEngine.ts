import JSZip from "jszip";
import { AuditIssue, AuditReport, FormatRule, PaperSize } from "@/types/format";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const TWIPS_PER_CM = 566.929;

const PAPER_DIMS_TWIPS: Record<PaperSize, { w: number; h: number; label: string }> = {
  A4: { w: 11906, h: 16838, label: "A4 (21 × 29.7 cm)" },
  Letter: { w: 12240, h: 15840, label: "US Letter (21.6 × 27.9 cm)" },
};

const cmToTwips = (cm: number) => Math.round(cm * TWIPS_PER_CM);
const twipsToCm = (twips: number) => Number((twips / TWIPS_PER_CM).toFixed(2));

type ParaRole = "cover" | "toc" | "h1" | "h2" | "h3" | "h4" | "caption" | "body" | "skip";

function getHeadingLeftCm(role: "h1" | "h2" | "h3" | "h4", rule: FormatRule): number {
  if (role === "h1" || role === "h2") return 0;
  if (role === "h3") return rule.id === "apa-standar" ? 0 : 0.6;
  return rule.id === "apa-standar" ? 1.27 : 1.2;
}

function getWAttr(el: Element | null, localName: string): string | null {
  if (!el) return null;
  return el.getAttributeNS(W_NS, localName) ?? el.getAttribute(`w:${localName}`);
}

function setWAttr(el: Element, localName: string, value: string) {
  el.setAttributeNS(W_NS, `w:${localName}`, value);
}

function removeWAttr(el: Element, localName: string) {
  el.removeAttributeNS(W_NS, localName);
  el.removeAttribute(`w:${localName}`);
}

function getDirectChild(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1) {
      const el = node as Element;
      if (el.localName === localName && el.namespaceURI === W_NS) return el;
    }
  }
  return null;
}

function getOrCreateChild(doc: Document, parent: Element, localName: string): Element {
  const existing = getDirectChild(parent, localName);
  if (existing) return existing;
  const created = doc.createElementNS(W_NS, `w:${localName}`);
  parent.appendChild(created);
  return created;
}

function getOrCreateFirstChild(doc: Document, parent: Element, localName: string): Element {
  const existing = getDirectChild(parent, localName);
  if (existing) return existing;
  const created = doc.createElementNS(W_NS, `w:${localName}`);
  parent.insertBefore(created, parent.firstChild);
  return created;
}

const PPR_ORDER = [
  "pStyle",
  "keepNext",
  "keepLines",
  "pageBreakBefore",
  "numPr",
  "tabs",
  "spacing",
  "ind",
  "jc",
  "outlineLvl",
];

function getOrCreatePPrChild(doc: Document, pPr: Element, localName: string): Element {
  const existing = getDirectChild(pPr, localName);
  if (existing) return existing;

  const created = doc.createElementNS(W_NS, `w:${localName}`);
  const targetIdx = PPR_ORDER.indexOf(localName);
  if (targetIdx !== -1) {
    for (let i = 0; i < pPr.childNodes.length; i++) {
      const node = pPr.childNodes[i];
      if (node.nodeType === 1) {
        const el = node as Element;
        const idx = PPR_ORDER.indexOf(el.localName);
        if (idx > targetIdx) {
          pPr.insertBefore(created, el);
          return created;
        }
      }
    }
  }
  pPr.appendChild(created);
  return created;
}

function isInsideTable(el: Element): boolean {
  let cur: Node | null = el.parentNode;
  while (cur) {
    if (cur.nodeType === 1) {
      const e = cur as Element;
      if (e.localName === "tc" && e.namespaceURI === W_NS) return true;
    }
    cur = cur.parentNode;
  }
  return false;
}

function getParagraphText(p: Element): string {
  let out = "";
  const walk = (node: Node) => {
    if (node.nodeType === 3) {
      out += node.nodeValue || "";
    } else if (node.nodeType === 1) {
      const el = node as Element;
      if (el.namespaceURI === W_NS && el.localName === "br") {
        out += "\n";
        return;
      }
      if (el.namespaceURI === W_NS && el.localName === "tab") {
        out += "\t";
        return;
      }
      for (let i = 0; i < node.childNodes.length; i++) {
        walk(node.childNodes[i]);
      }
    }
  };
  walk(p);
  return out.trim();
}

function hasPageBreak(p: Element): boolean {
  const brs = Array.from(p.getElementsByTagNameNS(W_NS, "br"));
  if (brs.some((b) => getWAttr(b, "type") === "page")) return true;
  const pPr = getDirectChild(p, "pPr");
  const pbb = pPr ? getDirectChild(pPr, "pageBreakBefore") : null;
  return Boolean(pbb && getWAttr(pbb, "val") !== "0");
}

function isTocLine(p: Element, text: string): boolean {
  const pPr = getDirectChild(p, "pPr");
  const pStyle = pPr ? getDirectChild(pPr, "pStyle") : null;
  const styleId = (getWAttr(pStyle, "val") || "").toLowerCase();
  if (styleId.startsWith("toc")) return true;

  const hasRunTab = p.getElementsByTagNameNS(W_NS, "tab").length > 0;
  const tabs = pPr ? getDirectChild(pPr, "tabs") : null;
  const hasDotLeader = Boolean(
    tabs &&
      Array.from(tabs.getElementsByTagNameNS(W_NS, "tab")).some(
        (t) => getWAttr(t, "leader") === "dot"
      )
  );
  return hasDotLeader || (hasRunTab && /\t\s*\d+$/.test(text));
}

function isBoldParagraph(p: Element): boolean {
  const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r")).filter(
    (r) => (r.textContent || "").trim().length > 0
  );
  if (runs.length === 0) return false;
  const rPr = getDirectChild(runs[0], "rPr");
  const b = rPr ? getDirectChild(rPr, "b") : null;
  return Boolean(b && getWAttr(b, "val") !== "0");
}

function classifyParagraph(p: Element, inCover: boolean): ParaRole {
  if (isInsideTable(p)) return "skip";
  if (p.getElementsByTagNameNS(W_NS, "drawing").length > 0) return "skip";
  if (p.getElementsByTagNameNS(W_NS, "fldSimple").length > 0) return "skip";
  if (p.getElementsByTagNameNS(W_NS, "fldChar").length > 0) return "skip";

  const text = getParagraphText(p);
  if (!text) return "skip";

  if (inCover) return "cover";
  if (isTocLine(p, text)) return "toc";

  const pPr = getDirectChild(p, "pPr");
  const pStyle = pPr ? getDirectChild(pPr, "pStyle") : null;
  const styleId = (getWAttr(pStyle, "val") || "").toLowerCase();
  const outlineEl = pPr ? getDirectChild(pPr, "outlineLvl") : null;
  const outlineVal = getWAttr(outlineEl, "val");
  const firstLine = text.split("\n")[0].trim();

  if (
    styleId === "caption" ||
    styleId.includes("keterangantabel") ||
    styleId.includes("keterangangambar") ||
    (/^(Tabel|Gambar|Table|Fig\.?|Figure)\s+[A-Z0-9]+(\.\d+)?(\s|:|\.)/i.test(firstLine) &&
      text.length < 180)
  ) {
    return "caption";
  }

  if (
    styleId === "heading1" ||
    styleId === "heading 1" ||
    outlineVal === "0" ||
    /^(BAB\s+[IVX0-9]+|DAFTAR\s+(ISI|TABEL|GAMBAR|PUSTAKA|LAMPIRAN)|KATA\s+PENGANTAR|ABSTRAK|ABSTRACT|REFERENCES|LAMPIRAN\s*$)/i.test(
      firstLine
    )
  ) {
    return "h1";
  }

  if (
    styleId === "heading4" ||
    styleId === "heading 4" ||
    outlineVal === "3" ||
    (/^\d+\.\d+\.\d+\.\d+\.?[\s\t]+\S+/.test(firstLine) && text.length < 140) ||
    (/^[a-z]\.[\s\t]+\S+/.test(firstLine) && isBoldParagraph(p) && text.length < 90)
  ) {
    return "h4";
  }

  if (
    styleId === "heading3" ||
    styleId === "heading 3" ||
    outlineVal === "2" ||
    (/^\d+\.\d+\.\d+\.?[\s\t]+\S+/.test(firstLine) && text.length < 140)
  ) {
    return "h3";
  }

  if (
    styleId === "heading2" ||
    styleId === "heading 2" ||
    outlineVal === "1" ||
    (/^\d+\.\d+\.?[\s\t]+\S+/.test(firstLine) && text.length < 140) ||
    (/^Lampiran\s+[A-Z0-9]+(\s|:|\.)/i.test(firstLine) && text.length < 140)
  ) {
    return "h2";
  }

  return "body";
}

function isCenteredOrList(
  p: Element,
  text: string
): { isCentered: boolean; isList: boolean; hasHanging: boolean } {
  const pPr = getDirectChild(p, "pPr");
  const jc = pPr ? getDirectChild(pPr, "jc") : null;
  const jcVal = (getWAttr(jc, "val") || "").toLowerCase();
  const hasNumPr = Boolean(pPr && getDirectChild(pPr, "numPr"));
  const ind = pPr ? getDirectChild(pPr, "ind") : null;
  const hasHanging = Boolean(ind && Number(getWAttr(ind, "hanging") || "0") > 0);
  const manualList = /^(\d+[\.\)]|[a-zA-Z][\.\)]|[-•–]|A-\d+:|B-\d+:)\s+/.test(text);
  return {
    isCentered: jcVal === "center",
    isList: hasNumPr || manualList,
    hasHanging,
  };
}

function readNormalStyleDefaults(stylesXml: Document | null) {
  let font = "Calibri";
  let sizePt = 11;
  let lineSpacing = 1.15;

  if (!stylesXml) return { font, sizePt, lineSpacing };

  const docDefaults = stylesXml.getElementsByTagNameNS(W_NS, "docDefaults")[0];
  if (docDefaults) {
    const rFonts = docDefaults.getElementsByTagNameNS(W_NS, "rFonts")[0];
    const sz = docDefaults.getElementsByTagNameNS(W_NS, "sz")[0];
    const spacing = docDefaults.getElementsByTagNameNS(W_NS, "spacing")[0];
    const f = getWAttr(rFonts, "ascii") || getWAttr(rFonts, "hAnsi");
    if (f) font = f;
    const szVal = getWAttr(sz, "val");
    if (szVal) sizePt = Number(szVal) / 2;
    const lineVal = getWAttr(spacing, "line");
    if (lineVal) lineSpacing = Number((Number(lineVal) / 240).toFixed(2));
  }

  const styles = Array.from(stylesXml.getElementsByTagNameNS(W_NS, "style"));
  const normal = styles.find((s) => getWAttr(s, "styleId") === "Normal");
  if (normal) {
    const rFonts = normal.getElementsByTagNameNS(W_NS, "rFonts")[0];
    const sz = normal.getElementsByTagNameNS(W_NS, "sz")[0];
    const spacing = normal.getElementsByTagNameNS(W_NS, "spacing")[0];
    const f = getWAttr(rFonts, "ascii") || getWAttr(rFonts, "hAnsi");
    if (f) font = f;
    const szVal = getWAttr(sz, "val");
    if (szVal) sizePt = Number(szVal) / 2;
    const lineVal = getWAttr(spacing, "line");
    if (lineVal) lineSpacing = Number((Number(lineVal) / 240).toFixed(2));
  }

  return { font, sizePt, lineSpacing };
}

function hasCoverPage(paragraphs: Element[]): boolean {
  for (let i = 0; i < Math.min(paragraphs.length, 30); i++) {
    const p = paragraphs[i];
    if (isInsideTable(p)) continue;
    const txt = getParagraphText(p);
    if (/^(BAB\s+I\b|DAFTAR\s+ISI\b)/i.test(txt)) return i > 2;
    if (hasPageBreak(p)) return i > 1;
  }
  return false;
}

function detectPaperLabel(w: number, h: number): string {
  const isMatch = (target: { w: number; h: number }) =>
    (Math.abs(w - target.w) <= 150 && Math.abs(h - target.h) <= 150) ||
    (Math.abs(h - target.w) <= 150 && Math.abs(w - target.h) <= 150);

  if (isMatch(PAPER_DIMS_TWIPS.A4)) return "A4";
  if (isMatch(PAPER_DIMS_TWIPS.Letter)) return "Letter";
  return `${twipsToCm(w)} × ${twipsToCm(h)} cm`;
}

export async function auditDocx(file: File, rule: FormatRule): Promise<AuditReport> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docEntry = zip.file("word/document.xml");
  if (!docEntry) {
    throw new Error("File tidak valid: word/document.xml tidak ditemukan.");
  }

  const parser = new DOMParser();
  const docXml = parser.parseFromString(await docEntry.async("text"), "application/xml");
  const stylesEntry = zip.file("word/styles.xml");
  const stylesXml = stylesEntry
    ? parser.parseFromString(await stylesEntry.async("text"), "application/xml")
    : null;

  const defaults = readNormalStyleDefaults(stylesXml);
  const issues: AuditIssue[] = [];
  const tol = rule.toleranceCm ?? 0.15;

  // 1. Cek Kertas, Margin, & Jumlah Kolom (section isi utama = sectPr terakhir)
  const sectPrs = Array.from(docXml.getElementsByTagNameNS(W_NS, "sectPr"));
  let detectedPaper = "Tidak terdeteksi";
  let detectedColumns = 1;
  let detectedMarginsCm: AuditReport["stats"]["detectedMarginsCm"] = null;
  let paperOk = true;
  let marginOk = true;
  let columnsOk = true;

  const primarySect = sectPrs[sectPrs.length - 1];
  if (primarySect) {
    const pgSz = getDirectChild(primarySect, "pgSz");
    if (pgSz) {
      const w = Number(getWAttr(pgSz, "w") || 0);
      const h = Number(getWAttr(pgSz, "h") || 0);
      detectedPaper = detectPaperLabel(w, h);
      if (detectedPaper !== rule.paper) {
        paperOk = false;
        issues.push({
          id: "paper-size",
          category: "paper",
          severity: "error",
          title: `Ukuran kertas bukan ${rule.paper}`,
          detail: `Terdeteksi ${detectedPaper}. Aturan membutuhkan ${PAPER_DIMS_TWIPS[rule.paper].label}.`,
          autoFixable: true,
        });
      }
    }

    const pgMar = getDirectChild(primarySect, "pgMar");
    if (pgMar) {
      const top = twipsToCm(Number(getWAttr(pgMar, "top") || 0));
      const bottom = twipsToCm(Number(getWAttr(pgMar, "bottom") || 0));
      const left = twipsToCm(Number(getWAttr(pgMar, "left") || 0));
      const right = twipsToCm(Number(getWAttr(pgMar, "right") || 0));
      detectedMarginsCm = { top, bottom, left, right };

      const diffs: string[] = [];
      if (Math.abs(top - rule.marginsCm.top) > tol) diffs.push(`Atas ${top} cm (harus ${rule.marginsCm.top} cm)`);
      if (Math.abs(left - rule.marginsCm.left) > tol) diffs.push(`Kiri ${left} cm (harus ${rule.marginsCm.left} cm)`);
      if (Math.abs(right - rule.marginsCm.right) > tol) diffs.push(`Kanan ${right} cm (harus ${rule.marginsCm.right} cm)`);
      if (Math.abs(bottom - rule.marginsCm.bottom) > tol) diffs.push(`Bawah ${bottom} cm (harus ${rule.marginsCm.bottom} cm)`);

      if (diffs.length > 0) {
        marginOk = false;
        issues.push({
          id: "page-margins",
          category: "margin",
          severity: "error",
          title: "Margin halaman belum sesuai aturan",
          detail: diffs.join(" · "),
          autoFixable: true,
        });
      }
    }

    const cols = getDirectChild(primarySect, "cols");
    const numCols = Number(getWAttr(cols, "num") || "1");
    detectedColumns = Number.isNaN(numCols) || numCols < 1 ? 1 : numCols;
    if (detectedColumns !== rule.columns) {
      columnsOk = false;
      issues.push({
        id: "column-layout",
        category: "columns",
        severity: "error",
        title: `Layout kolom belum sesuai (${rule.columns} kolom)`,
        detail: `Terdeteksi ${detectedColumns} kolom, sedangkan format ini mewajibkan ${rule.columns} kolom.`,
        autoFixable: true,
      });
    }
  }

  // 2. Cek Paragraf, Heading 1–4, Font, Spasi, Justify
  const paragraphs = Array.from(docXml.getElementsByTagNameNS(W_NS, "p"));
  const nonEmptyParagraphs = paragraphs.filter((p) => getParagraphText(p).length > 0);
  const detectedFonts = new Set<string>();
  const headingCounts = { h1: 0, h2: 0, h3: 0 };

  let inCover = hasCoverPage(paragraphs);
  let wrongFontRuns = 0;
  let wrongSizeRuns = 0;
  let wrongSpacingParas = 0;
  let unformattedHeadings = 0;
  let nonJustifiedBodies = 0;
  let doubleSpaceParas = 0;

  for (const p of paragraphs) {
    const text = getParagraphText(p);
    if (inCover && (hasPageBreak(p) || /^(BAB\s+I\b|DAFTAR\s+ISI\b)/i.test(text))) {
      inCover = false;
    }
    if (!text) continue;
    if (/ {2,}/.test(text)) doubleSpaceParas++;

    const role = classifyParagraph(p, inCover);
    const pPr = getDirectChild(p, "pPr");
    const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r")).filter(
      (r) => (r.textContent || "").trim().length > 0
    );

    if (role === "h1" || role === "h2" || role === "h3" || role === "h4") {
      if (role !== "h4") headingCounts[role]++;
      const targetPt =
        role === "h1"
          ? rule.headings.h1Pt
          : role === "h2"
          ? rule.headings.h2Pt
          : rule.headings.h3Pt;
      const hasOutline = Boolean(pPr && getDirectChild(pPr, "outlineLvl"));
      const hasKeepNext = Boolean(pPr && getDirectChild(pPr, "keepNext"));
      const firstRunPr = runs[0] ? getDirectChild(runs[0], "rPr") : null;
      const szEl = firstRunPr ? getDirectChild(firstRunPr, "sz") : null;
      const effPt = szEl && getWAttr(szEl, "val") ? Number(getWAttr(szEl, "val")) / 2 : defaults.sizePt;
      const colorEl = firstRunPr ? getDirectChild(firstRunPr, "color") : null;
      const colorVal = (getWAttr(colorEl, "val") || "").toUpperCase();
      const hasThemeColor = Boolean(colorEl && getWAttr(colorEl, "themeColor"));
      const isNonBlack =
        hasThemeColor ||
        Boolean(colorVal && colorVal !== "000000" && colorVal !== "AUTO" && colorVal !== "1A1A1A");

      const indEl = pPr ? getDirectChild(pPr, "ind") : null;
      const leftCm = indEl && getWAttr(indEl, "left") ? twipsToCm(Number(getWAttr(indEl, "left"))) : -1;
      const firstLineVal = indEl ? Number(getWAttr(indEl, "firstLine") || "0") : -1;
      const expectedLeftCm = getHeadingLeftCm(role, rule);
      const badIndent =
        leftCm < 0 || Math.abs(leftCm - expectedLeftCm) > 0.15 || firstLineVal !== 0;

      if (!hasOutline || !hasKeepNext || Math.abs(effPt - targetPt) > 0.5 || isNonBlack || badIndent) {
        unformattedHeadings++;
      }
    }

    if (role === "body") {
      const { isCentered, isList, hasHanging } = isCenteredOrList(p, text);
      const spacing = pPr ? getDirectChild(pPr, "spacing") : null;
      const lineVal = getWAttr(spacing, "line");
      const effSpacing = lineVal ? Number((Number(lineVal) / 240).toFixed(2)) : defaults.lineSpacing;
      if (Math.abs(effSpacing - rule.lineSpacing) > 0.15) {
        wrongSpacingParas++;
      }

      if (rule.justifyBody && !isCentered && !isList && !hasHanging && text.length > 80) {
        const jc = pPr ? getDirectChild(pPr, "jc") : null;
        const jcVal = (getWAttr(jc, "val") || "").toLowerCase();
        if (jcVal !== "both") {
          nonJustifiedBodies++;
        }
      }
    }

    for (const r of runs) {
      const rPr = getDirectChild(r, "rPr");
      const rFonts = rPr ? getDirectChild(rPr, "rFonts") : null;
      const sz = rPr ? getDirectChild(rPr, "sz") : null;
      const effFont = getWAttr(rFonts, "ascii") || getWAttr(rFonts, "hAnsi") || defaults.font;
      const effSize = sz && getWAttr(sz, "val") ? Number(getWAttr(sz, "val")) / 2 : defaults.sizePt;

      detectedFonts.add(effFont);
      if (effFont.toLowerCase() !== rule.fontFamily.toLowerCase()) wrongFontRuns++;
      if (role === "body" && Math.abs(effSize - rule.fontSizePt) > 0.5) {
        wrongSizeRuns++;
      }
    }
  }

  const fontOk = wrongFontRuns === 0;
  if (!fontOk) {
    issues.push({
      id: "font-family",
      category: "font",
      severity: "error",
      title: `Jenis font belum seragam (${rule.fontFamily})`,
      detail: `Ditemukan ${wrongFontRuns} bagian teks bukan ${rule.fontFamily}. Terdeteksi: ${Array.from(detectedFonts).join(", ")}.`,
      autoFixable: true,
    });
  }

  const sizeOk = wrongSizeRuns === 0;
  if (!sizeOk) {
    issues.push({
      id: "font-size",
      category: "font",
      severity: "warning",
      title: `Ukuran font paragraf isi belum seragam (${rule.fontSizePt}pt)`,
      detail: `${wrongSizeRuns} bagian teks isi memiliki ukuran berbeda dari ${rule.fontSizePt}pt.`,
      autoFixable: true,
    });
  }

  const spacingOk = wrongSpacingParas === 0;
  if (!spacingOk) {
    issues.push({
      id: "line-spacing",
      category: "spacing",
      severity: "error",
      title: `Spasi baris belum sesuai (${rule.lineSpacing})`,
      detail: `${wrongSpacingParas} paragraf memiliki spasi berbeda dari ${rule.lineSpacing}.`,
      autoFixable: true,
    });
  }

  const headingOk = unformattedHeadings === 0;
  if (!headingOk) {
    issues.push({
      id: "heading-hierarchy",
      category: "heading",
      severity: "warning",
      title: "Format Heading 1 / 2 / 3 / 4 belum standar",
      detail: `${unformattedHeadings} judul bab/subbab belum seragam (H1 tengah/0cm, H2 rata kiri 0cm, H3/H4 menjorok berjenjang, bold hitam, keepNext, & outline Daftar Isi).`,
      autoFixable: true,
    });
  }

  const alignOk = !rule.justifyBody || nonJustifiedBodies === 0;
  if (!alignOk) {
    issues.push({
      id: "body-justify",
      category: "alignment",
      severity: "warning",
      title: "Paragraf isi belum rata kanan-kiri (Justify)",
      detail: `${nonJustifiedBodies} paragraf naratif belum menggunakan perataan Justify.`,
      autoFixable: true,
    });
  }

  if (doubleSpaceParas > 0) {
    issues.push({
      id: "double-spaces",
      category: "structure",
      severity: "warning",
      title: "Terdeteksi spasi ganda",
      detail: `Ditemukan spasi berlebih pada ${doubleSpaceParas} paragraf. Bisa dibersihkan otomatis.`,
      autoFixable: true,
    });
  }

  const checks = [paperOk, marginOk, columnsOk, fontOk, sizeOk, spacingOk, headingOk, alignOk];
  const passedChecks = checks.filter(Boolean).length;
  const score = Math.round((passedChecks / checks.length) * 100);

  return {
    fileName: file.name,
    score,
    totalChecks: checks.length,
    passedChecks,
    issues,
    stats: {
      paragraphCount: nonEmptyParagraphs.length,
      sectionCount: sectPrs.length,
      detectedPaper,
      detectedColumns,
      detectedMarginsCm,
      detectedFonts: Array.from(detectedFonts),
      headingCounts,
    },
  };
}

function setBlackColor(doc: Document, rPr: Element) {
  const color = getOrCreateChild(doc, rPr, "color");
  removeWAttr(color, "themeColor");
  removeWAttr(color, "themeTint");
  removeWAttr(color, "themeShade");
  setWAttr(color, "val", "000000");
}

function setBoldOn(doc: Document, rPr: Element) {
  const b = getOrCreateChild(doc, rPr, "b");
  removeWAttr(b, "val");
  const bCs = getOrCreateChild(doc, rPr, "bCs");
  removeWAttr(bCs, "val");
}

function applyFontFamilyOnly(doc: Document, r: Element, fontFamily: string) {
  const rPr = getOrCreateFirstChild(doc, r, "rPr");
  const rFonts = getOrCreateChild(doc, rPr, "rFonts");
  setWAttr(rFonts, "ascii", fontFamily);
  setWAttr(rFonts, "hAnsi", fontFamily);
  setWAttr(rFonts, "cs", fontFamily);
  removeWAttr(rFonts, "asciiTheme");
  removeWAttr(rFonts, "hAnsiTheme");
  removeWAttr(rFonts, "cstheme");
}

function applyRunFormatting(
  doc: Document,
  r: Element,
  fontFamily: string,
  sizePt: number,
  options?: { forceBold?: boolean; forceBlack?: boolean }
) {
  applyFontFamilyOnly(doc, r, fontFamily);
  const rPr = getOrCreateFirstChild(doc, r, "rPr");

  const halfPt = String(Math.round(sizePt * 2));
  const sz = getOrCreateChild(doc, rPr, "sz");
  const szCs = getOrCreateChild(doc, rPr, "szCs");
  setWAttr(sz, "val", halfPt);
  setWAttr(szCs, "val", halfPt);

  if (options?.forceBold) setBoldOn(doc, rPr);
  if (options?.forceBlack) setBlackColor(doc, rPr);
}

function replaceHeadingTabsWithSpace(doc: Document, p: Element) {
  const tabs = Array.from(p.getElementsByTagNameNS(W_NS, "tab"));
  for (const tab of tabs) {
    if (tab.parentNode && (tab.parentNode as Element).localName === "r") {
      const t = doc.createElementNS(W_NS, "w:t");
      t.setAttribute("xml:space", "preserve");
      t.textContent = " ";
      tab.parentNode.replaceChild(t, tab);
    }
  }
}

// Auto-fit semua tabel agar tidak pernah kepotong di preset 2 kolom (IEEE/ACM) maupun margin sempit (LNCS)
function fitTablesToColumnWidth(doc: Document, rule: FormatRule) {
  const targetPaper = PAPER_DIMS_TWIPS[rule.paper];
  const bodyW =
    targetPaper.w - cmToTwips(rule.marginsCm.left) - cmToTwips(rule.marginsCm.right);
  const colW =
    rule.columns === 2
      ? Math.floor((bodyW - cmToTwips(rule.columnGapCm ?? 0.64)) / 2)
      : bodyW;

  const tables = Array.from(doc.getElementsByTagNameNS(W_NS, "tbl"));
  const tableFontPt = rule.columns === 2 ? 8 : rule.fontSizePt <= 10 ? 9 : null;

  for (const tbl of tables) {
    const tblPr = getOrCreateFirstChild(doc, tbl, "tblPr");
    const tblW = getDirectChild(tblPr, "tblW");
    const curW = tblW && getWAttr(tblW, "type") === "dxa" ? Number(getWAttr(tblW, "w") || "0") : 0;

    // Cek apakah tabel perlu di-autofit (mode 2 kolom atau lebar tabel > area cetak)
    if (rule.columns === 2 || curW === 0 || curW > colW) {
      const wEl = getOrCreateChild(doc, tblPr, "tblW");
      setWAttr(wEl, "w", "5000"); // 100% dari lebar kolom (dalam 1/50%)
      setWAttr(wEl, "type", "pct");

      const layout = getOrCreateChild(doc, tblPr, "tblLayout");
      setWAttr(layout, "type", "autofit");

      // Lepas lebar fixed dxa di setiap sel agar Word membagi kolom proporsional tanpa terpotong
      const cells = Array.from(tbl.getElementsByTagNameNS(W_NS, "tc"));
      for (const tc of cells) {
        const tcPr = getDirectChild(tc, "tcPr");
        const tcW = tcPr ? getDirectChild(tcPr, "tcW") : null;
        if (tcW) {
          setWAttr(tcW, "w", "0");
          setWAttr(tcW, "type", "auto");
        }
      }
    }

    // Sesuaikan ukuran font tabel untuk 2 kolom (8pt standar IEEE/ACM) atau preset 10pt (9pt)
    if (tableFontPt !== null) {
      const runs = Array.from(tbl.getElementsByTagNameNS(W_NS, "r"));
      for (const r of runs) {
        applyRunFormatting(doc, r, rule.fontFamily, tableFontPt);
      }
    }
  }
}

export async function autoFixDocx(file: File, rule: FormatRule): Promise<Blob> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docEntry = zip.file("word/document.xml");
  if (!docEntry) {
    throw new Error("File tidak valid: word/document.xml tidak ditemukan.");
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  const docXml = parser.parseFromString(await docEntry.async("text"), "application/xml");

  // 1. Rapikan Kertas (A4/Letter), Margin, dan Kolom di semua sectPr
  // Jika dokumen punya >1 section dan rule.columns === 2, jaga section pertama (Sampul/Daftar Isi) tetap 1 kolom
  const targetPaper = PAPER_DIMS_TWIPS[rule.paper];
  const sectPrs = Array.from(docXml.getElementsByTagNameNS(W_NS, "sectPr"));
  sectPrs.forEach((sectPr, idx) => {
    const pgSz = getOrCreateChild(docXml, sectPr, "pgSz");
    const isLandscape = getWAttr(pgSz, "orient") === "landscape";
    setWAttr(pgSz, "w", String(isLandscape ? targetPaper.h : targetPaper.w));
    setWAttr(pgSz, "h", String(isLandscape ? targetPaper.w : targetPaper.h));

    const pgMar = getOrCreateChild(docXml, sectPr, "pgMar");
    setWAttr(pgMar, "top", String(cmToTwips(rule.marginsCm.top)));
    setWAttr(pgMar, "bottom", String(cmToTwips(rule.marginsCm.bottom)));
    setWAttr(pgMar, "left", String(cmToTwips(rule.marginsCm.left)));
    setWAttr(pgMar, "right", String(cmToTwips(rule.marginsCm.right)));

    const isFrontMatterSect = sectPrs.length > 1 && idx === 0;
    const colsNum = isFrontMatterSect ? 1 : rule.columns;
    const cols = getOrCreateChild(docXml, sectPr, "cols");
    setWAttr(cols, "num", String(colsNum));
    if (colsNum === 2) {
      setWAttr(cols, "space", String(cmToTwips(rule.columnGapCm ?? 0.64)));
    } else {
      removeWAttr(cols, "space");
    }
  });

  const targetLine = String(Math.round(rule.lineSpacing * 240));
  const bodyAfterTwips = String(Math.round(rule.spaceAfterPt * 20));
  const paragraphs = Array.from(docXml.getElementsByTagNameNS(W_NS, "p"));
  let inCover = hasCoverPage(paragraphs);
  let inBibliography = false;

  for (const p of paragraphs) {
    const text = getParagraphText(p);
    if (inCover && (hasPageBreak(p) || /^(BAB\s+I\b|DAFTAR\s+ISI\b)/i.test(text))) {
      inCover = false;
    }

    const role = classifyParagraph(p, inCover);
    if (role === "h1") {
      inBibliography = /^(DAFTAR\s+PUSTAKA|REFERENCES)\b/i.test(text);
    }

    const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r"));

    for (const r of runs) {
      const tNodes = Array.from(r.getElementsByTagNameNS(W_NS, "t"));
      for (const t of tNodes) {
        if (t.textContent && / {2,}/.test(t.textContent)) {
          t.textContent = t.textContent.replace(/ {2,}/g, " ");
          t.setAttribute("xml:space", "preserve");
        }
      }
    }

    if (role === "cover" || role === "toc" || role === "skip") {
      for (const r of runs) {
        applyFontFamilyOnly(docXml, r, rule.fontFamily);
      }
      continue;
    }

    const pPr = getOrCreateFirstChild(docXml, p, "pPr");

    if (role === "h1" || role === "h2" || role === "h3" || role === "h4") {
      const level = role === "h1" ? "0" : role === "h2" ? "1" : role === "h3" ? "2" : "3";
      const sizePt =
        role === "h1"
          ? rule.headings.h1Pt
          : role === "h2"
          ? rule.headings.h2Pt
          : rule.headings.h3Pt;
      const jcVal = role === "h1" && rule.headings.h1Center ? "center" : "left";

      const oldTabs = getDirectChild(pPr, "tabs");
      if (oldTabs) pPr.removeChild(oldTabs);
      replaceHeadingTabsWithSpace(docXml, p);

      getOrCreatePPrChild(docXml, pPr, "keepNext");

      const spacing = getOrCreatePPrChild(docXml, pPr, "spacing");
      const zeroExtra = rule.spaceAfterPt === 0;
      setWAttr(spacing, "before", zeroExtra ? "0" : role === "h1" ? "0" : role === "h2" ? "240" : "160");
      setWAttr(spacing, "after", zeroExtra ? "0" : role === "h1" ? "240" : role === "h2" ? "120" : "80");
      setWAttr(spacing, "line", targetLine);
      setWAttr(spacing, "lineRule", "auto");

      const leftCm = getHeadingLeftCm(role, rule);
      const ind = getOrCreatePPrChild(docXml, pPr, "ind");
      removeWAttr(ind, "hanging");
      setWAttr(ind, "left", String(cmToTwips(leftCm)));
      setWAttr(ind, "firstLine", "0");

      setWAttr(getOrCreatePPrChild(docXml, pPr, "jc"), "val", jcVal);
      setWAttr(getOrCreatePPrChild(docXml, pPr, "outlineLvl"), "val", level);

      for (const r of runs) {
        applyRunFormatting(docXml, r, rule.fontFamily, sizePt, {
          forceBold: true,
          forceBlack: true,
        });
      }
      continue;
    }

    if (role === "caption") {
      if (/^(Tabel|Table)\b/i.test(text)) {
        getOrCreatePPrChild(docXml, pPr, "keepNext");
      }
      const spacing = getOrCreatePPrChild(docXml, pPr, "spacing");
      setWAttr(spacing, "before", "120");
      setWAttr(spacing, "after", "100");
      setWAttr(spacing, "line", "276");
      setWAttr(spacing, "lineRule", "auto");

      const ind = getOrCreatePPrChild(docXml, pPr, "ind");
      removeWAttr(ind, "hanging");
      setWAttr(ind, "left", "0");
      setWAttr(ind, "firstLine", "0");

      setWAttr(getOrCreatePPrChild(docXml, pPr, "jc"), "val", "center");

      for (const r of runs) {
        applyRunFormatting(docXml, r, rule.fontFamily, Math.max(8, rule.fontSizePt - 1), {
          forceBold: true,
          forceBlack: true,
        });
      }
      continue;
    }

    // role === "body"
    const { isCentered, isList, hasHanging } = isCenteredOrList(p, text);
    const isShortLeadIn = text.endsWith(":") && text.length < 140;

    const spacing = getOrCreatePPrChild(docXml, pPr, "spacing");
    setWAttr(spacing, "line", targetLine);
    setWAttr(spacing, "lineRule", "auto");
    if (!isCentered) {
      setWAttr(spacing, "before", "0");
      setWAttr(spacing, "after", isList ? String(Math.min(60, Number(bodyAfterTwips))) : bodyAfterTwips);
    }

    if (!isCentered && !inBibliography && !hasHanging && text.length > 60) {
      setWAttr(getOrCreatePPrChild(docXml, pPr, "jc"), "val", rule.justifyBody ? "both" : "left");
    }

    if (
      rule.firstLineIndentCm > 0 &&
      !isCentered &&
      !isList &&
      !hasHanging &&
      !inBibliography &&
      !isShortLeadIn &&
      text.length > 80
    ) {
      const ind = getOrCreatePPrChild(docXml, pPr, "ind");
      setWAttr(ind, "firstLine", String(cmToTwips(rule.firstLineIndentCm)));
    }

    for (const r of runs) {
      const rPr = getDirectChild(r, "rPr");
      const colorEl = rPr ? getDirectChild(rPr, "color") : null;
      const curColor = (getWAttr(colorEl, "val") || "").toUpperCase();
      const isAccidentalBlue =
        Boolean(colorEl && getWAttr(colorEl, "themeColor")) ||
        curColor === "2F5496" ||
        curColor === "1F4E79" ||
        curColor === "4472C4";

      applyRunFormatting(docXml, r, rule.fontFamily, rule.fontSizePt, {
        forceBlack: isAccidentalBlue || !curColor,
      });
    }
  }

  // 2. Auto-fit seluruh tabel agar tidak kepotong di preset 2 kolom maupun margin sempit
  fitTablesToColumnWidth(docXml, rule);

  zip.file("word/document.xml", serializer.serializeToString(docXml));

  // 3. Perbarui Normal & Heading1–Heading4 di word/styles.xml
  const stylesEntry = zip.file("word/styles.xml");
  if (stylesEntry) {
    const stylesXml = parser.parseFromString(await stylesEntry.async("text"), "application/xml");
    const styles = Array.from(stylesXml.getElementsByTagNameNS(W_NS, "style"));

    const styleConfig: Record<
      string,
      { pt: number; bold: boolean; black: boolean; center?: boolean; leftCm?: number }
    > = {
      Normal: { pt: rule.fontSizePt, bold: false, black: true },
      Heading1: { pt: rule.headings.h1Pt, bold: true, black: true, center: rule.headings.h1Center, leftCm: 0 },
      Heading2: { pt: rule.headings.h2Pt, bold: true, black: true, center: false, leftCm: 0 },
      Heading3: { pt: rule.headings.h3Pt, bold: true, black: true, center: false, leftCm: getHeadingLeftCm("h3", rule) },
      Heading4: { pt: rule.headings.h3Pt, bold: true, black: true, center: false, leftCm: getHeadingLeftCm("h4", rule) },
    };

    for (const s of styles) {
      const sid = getWAttr(s, "styleId") || "";
      const cfg = styleConfig[sid];
      if (!cfg) continue;

      const rPr = getOrCreateChild(stylesXml, s, "rPr");
      const rFonts = getOrCreateChild(stylesXml, rPr, "rFonts");
      setWAttr(rFonts, "ascii", rule.fontFamily);
      setWAttr(rFonts, "hAnsi", rule.fontFamily);
      setWAttr(rFonts, "cs", rule.fontFamily);
      removeWAttr(rFonts, "asciiTheme");
      removeWAttr(rFonts, "hAnsiTheme");
      removeWAttr(rFonts, "cstheme");

      const halfPt = String(Math.round(cfg.pt * 2));
      setWAttr(getOrCreateChild(stylesXml, rPr, "sz"), "val", halfPt);
      setWAttr(getOrCreateChild(stylesXml, rPr, "szCs"), "val", halfPt);
      if (cfg.bold) setBoldOn(stylesXml, rPr);
      if (cfg.black) setBlackColor(stylesXml, rPr);

      const pPr = getOrCreateChild(stylesXml, s, "pPr");
      const spacing = getOrCreatePPrChild(stylesXml, pPr, "spacing");
      setWAttr(spacing, "line", targetLine);
      setWAttr(spacing, "lineRule", "auto");
      setWAttr(spacing, "after", bodyAfterTwips);
      if (typeof cfg.leftCm === "number") {
        const ind = getOrCreatePPrChild(stylesXml, pPr, "ind");
        removeWAttr(ind, "hanging");
        setWAttr(ind, "left", String(cmToTwips(cfg.leftCm)));
        setWAttr(ind, "firstLine", "0");
      }
      if (typeof cfg.center === "boolean") {
        setWAttr(getOrCreatePPrChild(stylesXml, pPr, "jc"), "val", cfg.center ? "center" : "left");
      }
    }
    zip.file("word/styles.xml", serializer.serializeToString(stylesXml));
  }

  return await zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}