import JSZip from "jszip";
import type { FormatRule, AuditIssue, AuditReport } from "@/types/format";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";
const CM_TO_TWIP = 566.9291338583;

const PPR_SEQUENCE = [
  "pStyle",
  "keepNext",
  "keepLines",
  "pageBreakBefore",
  "widowControl",
  "numPr",
  "pBdr",
  "shd",
  "tabs",
  "spacing",
  "ind",
  "jc",
  "outlineLvl",
  "rPr",
  "sectPr",
];

const RPR_SEQUENCE = [
  "rStyle",
  "rFonts",
  "b",
  "bCs",
  "i",
  "iCs",
  "caps",
  "color",
  "sz",
  "szCs",
  "highlight",
  "u",
  "shd",
];

const SECTPR_SEQUENCE = [
  "headerReference",
  "footerReference",
  "type",
  "pgSz",
  "pgMar",
  "pgNumType",
  "cols",
  "titlePg",
  "docGrid",
];

const FRONT_MATTER_RE =
  /^(KATA PENGANTAR|ABSTRAK|ABSTRACT|DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR LAMPIRAN|LEMBAR PENGESAHAN|SURAT PERNYATAAN|BAB\s+[IVX0-9]+|DAFTAR PUSTAKA|REFERENCES|BIBLIOGRAPHY)\b/i;
const COVER_ANCHOR_RE = /^(HALAMAN JUDUL|COVER|SAMPUL)\s*$/i;
const BAB_ONLY_RE = /^BAB\s+[IVX0-9]+\s*$/i;
const H1_TEXT_RE =
  /^(BAB\s+[IVX0-9]+|KATA PENGANTAR|ABSTRAK|ABSTRACT|DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR LAMPIRAN|DAFTAR PUSTAKA|REFERENCES|BIBLIOGRAPHY|LAMPIRAN)\b/i;
const H4_TEXT_RE = /^\d+\.\d+\.\d+\.\d+\.?\s+\S/;
const H3_TEXT_RE = /^\d+\.\d+\.\d+\.?\s+\S/;
const H2_TEXT_RE = /^\d+\.\d+\.?\s+\S/;
const CAPTION_RE = /^(Tabel|Table|Gambar|Figure|Fig\.?)\s+\d/i;
const MANUAL_LIST_RE = /^(\d+[.)]\s*\S|[a-zA-Z][.)]\s+\S|[-–—•●○▪▫*]\s+\S)/;
const SIGNATURE_RE =
  /^([A-Z][a-z]+,\s+\w+\s+\d{4}|Penulis|Penyusun|Mahasiswa)\s*$/i;
const TOC_DOTS_RE = /\.{4,}\s*\d+\s*$/;

const cmToTwip = (cm: number) => Math.round(cm * CM_TO_TWIP);
const twipToCm = (twip: number) => Number((twip / CM_TO_TWIP).toFixed(2));

function getWAttr(el: Element | null, name: string): string | null {
  if (!el) return null;
  return el.getAttribute(`w:${name}`) ?? el.getAttributeNS(W_NS, name);
}

function setWAttr(el: Element, name: string, value: string): void {
  el.setAttribute(`w:${name}`, value);
}

function findDirectChild(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === localName) {
      return node as Element;
    }
  }
  return null;
}

function removeDirectChildren(parent: Element, localName: string): void {
  const toRemove: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const node = parent.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === localName) {
      toRemove.push(node as Element);
    }
  }
  for (const el of toRemove) parent.removeChild(el);
}

function getOrCreateFirstChild(
  doc: Document,
  parent: Element,
  localName: string
): Element {
  const existing = findDirectChild(parent, localName);
  if (existing) return existing;
  const el = doc.createElementNS(W_NS, `w:${localName}`);
  parent.insertBefore(el, parent.firstChild);
  return el;
}

function getOrCreateOrderedChild(
  doc: Document,
  parent: Element,
  localName: string,
  sequence: string[]
): Element {
  const existing = findDirectChild(parent, localName);
  if (existing) return existing;

  const el = doc.createElementNS(W_NS, `w:${localName}`);
  const targetRank = sequence.indexOf(localName);
  const rank = targetRank === -1 ? sequence.length : targetRank;

  let insertBeforeNode: ChildNode | null = null;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType !== 1) continue;
    const childRank = sequence.indexOf((child as Element).localName);
    const effectiveRank = childRank === -1 ? sequence.length : childRank;
    if (effectiveRank > rank) {
      insertBeforeNode = child;
      break;
    }
  }

  parent.insertBefore(el, insertBeforeNode);
  return el;
}

function isInsideTable(el: Element): boolean {
  let curr: Node | null = el.parentNode;
  while (curr && curr.nodeType === 1) {
    if ((curr as Element).localName === "tc") return true;
    curr = curr.parentNode;
  }
  return false;
}

function getParagraphText(p: Element): string {
  const parts: string[] = [];
  const tNodes = p.getElementsByTagNameNS(W_NS, "t");
  for (let i = 0; i < tNodes.length; i++) {
    parts.push(tNodes[i].textContent ?? "");
  }
  return parts.join("").trim();
}

// Deteksi paragraf tersembunyi (anchor TOC seperti "HALAMAN JUDUL" putih #FFFFFF / vanish)
function isHiddenTocAnchor(p: Element, txt: string): boolean {
  if (COVER_ANCHOR_RE.test(txt)) return true;
  if (p.getElementsByTagNameNS(W_NS, "vanish").length > 0) return true;
  const runs = p.getElementsByTagNameNS(W_NS, "r");
  if (runs.length === 0) return false;
  let hasTextRun = false;
  let allWhite = true;
  for (let i = 0; i < runs.length; i++) {
    const r = runs[i];
    if (!(r.textContent ?? "").trim()) continue;
    hasTextRun = true;
    const rPr = findDirectChild(r, "rPr");
    const col = getWAttr(rPr ? findDirectChild(rPr, "color") : null, "val");
    if (!col || col.toUpperCase() !== "FFFFFF") {
      allWhite = false;
      break;
    }
  }
  return hasTextRun && allWhite;
}

function cleanSpacesInParagraph(p: Element): void {
  const tNodes = p.getElementsByTagNameNS(W_NS, "t");
  for (let i = 0; i < tNodes.length; i++) {
    const t = tNodes[i];
    const raw = t.textContent ?? "";
    if (!raw) continue;
    let cleaned = raw.replace(/[ \t]{2,}/g, " ");
    if (i === 0) {
      cleaned = cleaned.replace(/^(\d+\.)([A-Za-z])/, "$1 $2");
    }
    if (cleaned !== raw) {
      t.textContent = cleaned;
      t.setAttributeNS(XML_NS, "xml:space", "preserve");
    }
  }
}

function uppercaseParagraphText(p: Element): void {
  const tNodes = p.getElementsByTagNameNS(W_NS, "t");
  for (let i = 0; i < tNodes.length; i++) {
    const t = tNodes[i];
    if (t.textContent) {
      t.textContent = t.textContent.toUpperCase();
    }
  }
}

function applyRunFormatting(
  doc: Document,
  p: Element,
  opts: {
    font: string;
    sizeHalfPt?: number;
    color?: string;
    bold?: boolean;
    italic?: boolean;
    caps?: boolean;
  }
): void {
  const runs = p.getElementsByTagNameNS(W_NS, "r");
  for (let i = 0; i < runs.length; i++) {
    const r = runs[i];
    const rPr = getOrCreateFirstChild(doc, r, "rPr");

    const rFonts = getOrCreateOrderedChild(doc, rPr, "rFonts", RPR_SEQUENCE);
    setWAttr(rFonts, "ascii", opts.font);
    setWAttr(rFonts, "hAnsi", opts.font);
    setWAttr(rFonts, "cs", opts.font);
    setWAttr(rFonts, "eastAsia", opts.font);

    if (opts.sizeHalfPt !== undefined) {
      const sz = getOrCreateOrderedChild(doc, rPr, "sz", RPR_SEQUENCE);
      setWAttr(sz, "val", String(opts.sizeHalfPt));
      const szCs = getOrCreateOrderedChild(doc, rPr, "szCs", RPR_SEQUENCE);
      setWAttr(szCs, "val", String(opts.sizeHalfPt));
    }

    if (opts.color !== undefined) {
      const color = getOrCreateOrderedChild(doc, rPr, "color", RPR_SEQUENCE);
      setWAttr(color, "val", opts.color);
    }

    if (opts.bold === true) {
      const b = getOrCreateOrderedChild(doc, rPr, "b", RPR_SEQUENCE);
      b.removeAttribute("w:val");
      const bCs = getOrCreateOrderedChild(doc, rPr, "bCs", RPR_SEQUENCE);
      bCs.removeAttribute("w:val");
    } else if (opts.bold === false) {
      const b = getOrCreateOrderedChild(doc, rPr, "b", RPR_SEQUENCE);
      setWAttr(b, "val", "0");
      const bCs = getOrCreateOrderedChild(doc, rPr, "bCs", RPR_SEQUENCE);
      setWAttr(bCs, "val", "0");
    }

    if (opts.italic === true) {
      const it = getOrCreateOrderedChild(doc, rPr, "i", RPR_SEQUENCE);
      it.removeAttribute("w:val");
      const itCs = getOrCreateOrderedChild(doc, rPr, "iCs", RPR_SEQUENCE);
      itCs.removeAttribute("w:val");
    } else if (opts.italic === false) {
      const it = getOrCreateOrderedChild(doc, rPr, "i", RPR_SEQUENCE);
      setWAttr(it, "val", "0");
      const itCs = getOrCreateOrderedChild(doc, rPr, "iCs", RPR_SEQUENCE);
      setWAttr(itCs, "val", "0");
    }

    if (opts.caps === true) {
      const caps = getOrCreateOrderedChild(doc, rPr, "caps", RPR_SEQUENCE);
      caps.removeAttribute("w:val");
    } else if (opts.caps === false) {
      removeDirectChildren(rPr, "caps");
    }

    removeDirectChildren(rPr, "highlight");
    removeDirectChildren(rPr, "shd");
  }
}

function setSpacing(
  doc: Document,
  pPr: Element,
  lineTwip: number,
  beforeTwip: number,
  afterTwip: number
): void {
  const sp = getOrCreateOrderedChild(doc, pPr, "spacing", PPR_SEQUENCE);
  setWAttr(sp, "line", String(lineTwip));
  setWAttr(sp, "lineRule", "auto");
  setWAttr(sp, "before", String(beforeTwip));
  setWAttr(sp, "after", String(afterTwip));
}

function setIndent(
  doc: Document,
  pPr: Element,
  attrs: { left?: number; firstLine?: number; hanging?: number }
): void {
  removeDirectChildren(pPr, "ind");
  const ind = getOrCreateOrderedChild(doc, pPr, "ind", PPR_SEQUENCE);
  if (attrs.left !== undefined) setWAttr(ind, "left", String(attrs.left));
  if (attrs.firstLine !== undefined)
    setWAttr(ind, "firstLine", String(attrs.firstLine));
  if (attrs.hanging !== undefined)
    setWAttr(ind, "hanging", String(attrs.hanging));
}

function setAlignment(doc: Document, pPr: Element, val: string): void {
  const jc = getOrCreateOrderedChild(doc, pPr, "jc", PPR_SEQUENCE);
  setWAttr(jc, "val", val);
}

function detectHeadingLevel(
  pStyleVal: string,
  txt: string,
  prevWasBabOnly: boolean
): 0 | 1 | 2 | 3 | 4 {
  if (COVER_ANCHOR_RE.test(txt)) return 0;
  if (pStyleVal === "Heading1" || H1_TEXT_RE.test(txt) || prevWasBabOnly) {
    return 1;
  }
  if (pStyleVal === "Heading4" || H4_TEXT_RE.test(txt)) return 4;
  if (pStyleVal === "Heading3" || H3_TEXT_RE.test(txt)) return 3;
  if (pStyleVal === "Heading2" || H2_TEXT_RE.test(txt)) return 2;
  return 0;
}

function normalizeCoverTable(doc: Document, tbl: Element, font: string): void {
  const ps = tbl.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    applyRunFormatting(doc, ps[i], { font, color: "000000" });
  }
}

function normalizeTable(
  doc: Document,
  tbl: Element,
  font: string,
  isTwoColumn: boolean
): void {
  const tblPr = getOrCreateFirstChild(doc, tbl, "tblPr");

  const tblW = getOrCreateFirstChild(doc, tblPr, "tblW");
  setWAttr(tblW, "w", "5000");
  setWAttr(tblW, "type", "pct");

  removeDirectChildren(tblPr, "tblLayout");
  const layout = doc.createElementNS(W_NS, "w:tblLayout");
  setWAttr(layout, "type", "autofit");
  tblPr.appendChild(layout);

  removeDirectChildren(tblPr, "tblBorders");
  const borders = doc.createElementNS(W_NS, "w:tblBorders");
  for (const side of [
    "top",
    "left",
    "bottom",
    "right",
    "insideH",
    "insideV",
  ]) {
    const b = doc.createElementNS(W_NS, `w:${side}`);
    setWAttr(b, "val", "single");
    setWAttr(b, "sz", "4");
    setWAttr(b, "space", "0");
    setWAttr(b, "color", "888888");
    borders.appendChild(b);
  }
  tblPr.appendChild(borders);

  const cellFontHalfPt = isTwoColumn ? 16 : 20;
  const rows: Element[] = [];
  for (let i = 0; i < tbl.childNodes.length; i++) {
    const n = tbl.childNodes[i];
    if (n.nodeType === 1 && (n as Element).localName === "tr") {
      rows.push(n as Element);
    }
  }

  rows.forEach((tr, rIdx) => {
    const trPr = getOrCreateFirstChild(doc, tr, "trPr");
    if (!findDirectChild(trPr, "cantSplit")) {
      trPr.appendChild(doc.createElementNS(W_NS, "w:cantSplit"));
    }
    if (rIdx === 0 && !findDirectChild(trPr, "tblHeader")) {
      trPr.appendChild(doc.createElementNS(W_NS, "w:tblHeader"));
    }

    for (let c = 0; c < tr.childNodes.length; c++) {
      const node = tr.childNodes[c];
      if (node.nodeType !== 1 || (node as Element).localName !== "tc") continue;
      const tc = node as Element;
      const tcPr = getOrCreateFirstChild(doc, tc, "tcPr");

      const tcW = findDirectChild(tcPr, "tcW");
      if (tcW) {
        setWAttr(tcW, "w", "0");
        setWAttr(tcW, "type", "auto");
      }

      removeDirectChildren(tcPr, "shd");
      const shd = doc.createElementNS(W_NS, "w:shd");
      setWAttr(shd, "val", "clear");
      setWAttr(shd, "color", "auto");
      setWAttr(shd, "fill", rIdx === 0 ? "EAEAEA" : "auto");
      tcPr.appendChild(shd);

      removeDirectChildren(tcPr, "tcMar");
      const tcMar = doc.createElementNS(W_NS, "w:tcMar");
      for (const [side, val] of [
        ["top", "80"],
        ["bottom", "80"],
        ["left", "120"],
        ["right", "120"],
      ]) {
        const m = doc.createElementNS(W_NS, `w:${side}`);
        setWAttr(m, "w", val);
        setWAttr(m, "type", "dxa");
        tcMar.appendChild(m);
      }
      tcPr.appendChild(tcMar);

      const cellPs: Element[] = [];
      for (let pIdx = 0; pIdx < tc.childNodes.length; pIdx++) {
        const pn = tc.childNodes[pIdx];
        if (pn.nodeType === 1 && (pn as Element).localName === "p") {
          cellPs.push(pn as Element);
        }
      }
      if (cellPs.length > 1) {
        for (const cp of cellPs) {
          if (!getParagraphText(cp)) tc.removeChild(cp);
        }
      }

      for (let pIdx = 0; pIdx < tc.childNodes.length; pIdx++) {
        const pn = tc.childNodes[pIdx];
        if (pn.nodeType !== 1 || (pn as Element).localName !== "p") continue;
        const cp = pn as Element;
        cleanSpacesInParagraph(cp);
        const txt = getParagraphText(cp);
        const pPr = getOrCreateFirstChild(doc, cp, "pPr");
        setSpacing(doc, pPr, 240, 20, 20);
        removeDirectChildren(pPr, "ind");
        const isShortNum = txt.length <= 4 && /^\d+$/.test(txt);
        setAlignment(doc, pPr, rIdx === 0 || isShortNum ? "center" : "left");
        applyRunFormatting(doc, cp, {
          font,
          sizeHalfPt: cellFontHalfPt,
          color: "000000",
          bold: rIdx === 0 ? true : undefined,
          italic: rIdx === 0 ? false : undefined,
          caps: false,
        });
      }
    }
  });
}

function syncStylesXml(stylesDoc: Document, rule: FormatRule): void {
  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
  const h2HalfPt = Math.round(rule.headings.h2Pt * 2);
  const h3HalfPt = Math.round(rule.headings.h3Pt * 2);
  const lineTwip = Math.round(rule.lineSpacing * 240);

  const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
  for (let i = 0; i < styles.length; i++) {
    const st = styles[i];
    const styleId = getWAttr(st, "styleId");
    if (
      styleId !== "Normal" &&
      styleId !== "Heading1" &&
      styleId !== "Heading2" &&
      styleId !== "Heading3" &&
      styleId !== "Heading4"
    ) {
      continue;
    }

    const rPr = getOrCreateFirstChild(stylesDoc, st, "rPr");
    const rFonts = getOrCreateOrderedChild(
      stylesDoc,
      rPr,
      "rFonts",
      RPR_SEQUENCE
    );
    setWAttr(rFonts, "ascii", font);
    setWAttr(rFonts, "hAnsi", font);
    setWAttr(rFonts, "cs", font);
    setWAttr(rFonts, "eastAsia", font);

    const color = getOrCreateOrderedChild(
      stylesDoc,
      rPr,
      "color",
      RPR_SEQUENCE
    );
    setWAttr(color, "val", "000000");

    const szVal =
      styleId === "Heading1"
        ? h1HalfPt
        : styleId === "Heading2"
        ? h2HalfPt
        : styleId === "Heading3" || styleId === "Heading4"
        ? h3HalfPt
        : bodyHalfPt;

    const sz = getOrCreateOrderedChild(stylesDoc, rPr, "sz", RPR_SEQUENCE);
    setWAttr(sz, "val", String(szVal));
    const szCs = getOrCreateOrderedChild(stylesDoc, rPr, "szCs", RPR_SEQUENCE);
    setWAttr(szCs, "val", String(szVal));

    const pPr = getOrCreateFirstChild(stylesDoc, st, "pPr");
    if (styleId === "Heading1") {
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      b.removeAttribute("w:val");
      const caps = getOrCreateOrderedChild(stylesDoc, rPr, "caps", RPR_SEQUENCE);
      caps.removeAttribute("w:val");
      setAlignment(stylesDoc, pPr, "center");
      setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
      setSpacing(stylesDoc, pPr, lineTwip, 0, 240);
    } else if (styleId === "Heading2") {
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      b.removeAttribute("w:val");
      setAlignment(stylesDoc, pPr, "left");
      setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
    } else if (styleId === "Heading3") {
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      b.removeAttribute("w:val");
      setAlignment(stylesDoc, pPr, "left");
      setIndent(stylesDoc, pPr, { left: 340, firstLine: 0 });
    } else if (styleId === "Heading4") {
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      setWAttr(b, "val", "0");
      setAlignment(stylesDoc, pPr, "left");
      setIndent(stylesDoc, pPr, { left: 680, firstLine: 0 });
    }
  }
}

export async function auditDocx(
  file: File,
  rule: FormatRule
): Promise<AuditReport> {
  const zip = await JSZip.loadAsync(file);
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const doc = parser.parseFromString(
    await docFile.async("text"),
    "application/xml"
  );

  const issues: AuditIssue[] = [];
  const totalChecks = 8;
  let passedChecks = 0;

  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const lastSect = sectPrs.length > 0 ? sectPrs[sectPrs.length - 1] : null;
  const tol = rule.toleranceCm ?? 0.2;

  // 1. Ukuran Kertas
  const pgSz = lastSect ? findDirectChild(lastSect, "pgSz") : null;
  const actualW = Number(getWAttr(pgSz, "w") ?? 0);
  const actualH = Number(getWAttr(pgSz, "h") ?? 0);
  const expectedW = rule.paper === "Letter" ? 12240 : 11906;
  const expectedH = rule.paper === "Letter" ? 15840 : 16838;
  const detectedPaper =
    actualW > 0
      ? Math.abs(actualW - 11906) <= 120 && Math.abs(actualH - 16838) <= 120
        ? "A4"
        : Math.abs(actualW - 12240) <= 120 && Math.abs(actualH - 15840) <= 120
        ? "Letter"
        : `${twipToCm(actualW)} × ${twipToCm(actualH)} cm`
      : "Tidak terbaca";

  if (
    Math.abs(actualW - expectedW) <= 120 &&
    Math.abs(actualH - expectedH) <= 120
  ) {
    passedChecks++;
  } else {
    issues.push({
      id: "paper-size",
      category: "paper",
      severity: "error",
      title: `Ukuran kertas bukan ${rule.paper}`,
      detail: `Terdeteksi ${detectedPaper}, standar preset membutuhkan ${rule.paper}.`,
      autoFixable: true,
    });
  }

  // 2. Margin Halaman
  const pgMar = lastSect ? findDirectChild(lastSect, "pgMar") : null;
  const detectedMarginsCm = pgMar
    ? {
        top: twipToCm(Number(getWAttr(pgMar, "top") ?? 0)),
        bottom: twipToCm(Number(getWAttr(pgMar, "bottom") ?? 0)),
        left: twipToCm(Number(getWAttr(pgMar, "left") ?? 0)),
        right: twipToCm(Number(getWAttr(pgMar, "right") ?? 0)),
      }
    : null;

  const marginOk =
    detectedMarginsCm !== null &&
    Math.abs(detectedMarginsCm.top - rule.marginsCm.top) <= tol &&
    Math.abs(detectedMarginsCm.bottom - rule.marginsCm.bottom) <= tol &&
    Math.abs(detectedMarginsCm.left - rule.marginsCm.left) <= tol &&
    Math.abs(detectedMarginsCm.right - rule.marginsCm.right) <= tol;

  if (marginOk) {
    passedChecks++;
  } else {
    const actualStr = detectedMarginsCm
      ? `Atas ${detectedMarginsCm.top}, Bawah ${detectedMarginsCm.bottom}, Kiri ${detectedMarginsCm.left}, Kanan ${detectedMarginsCm.right} cm`
      : "Tidak terbaca";
    issues.push({
      id: "margins",
      category: "margin",
      severity: "error",
      title: "Margin halaman belum sesuai standar",
      detail: `Saat ini: ${actualStr}. Standar: ${rule.marginsCm.top}/${rule.marginsCm.bottom}/${rule.marginsCm.left}/${rule.marginsCm.right} cm.`,
      autoFixable: true,
    });
  }

  // 3. Jumlah Kolom
  const colsEl = lastSect ? findDirectChild(lastSect, "cols") : null;
  const detectedColumns = Number(getWAttr(colsEl, "num") ?? 1);
  if (detectedColumns === rule.columns) {
    passedChecks++;
  } else {
    issues.push({
      id: "columns",
      category: "columns",
      severity: "error",
      title: `Jumlah kolom (${detectedColumns}) tidak sesuai`,
      detail: `Preset ${rule.name} membutuhkan layout ${rule.columns} kolom.`,
      autoFixable: true,
    });
  }

  // 4 & 5. Font Family, Font Size, & Warna Teks
  const fontCounts = new Map<string, number>();
  const sizeCounts = new Map<number, number>();
  let nonBlackRuns = 0;
  const runs = doc.getElementsByTagNameNS(W_NS, "r");

  for (let i = 0; i < runs.length; i++) {
    const rPr = findDirectChild(runs[i], "rPr");
    if (!rPr) continue;
    const rf = findDirectChild(rPr, "rFonts");
    const fname = getWAttr(rf, "ascii") ?? getWAttr(rf, "hAnsi");
    if (fname) fontCounts.set(fname, (fontCounts.get(fname) ?? 0) + 1);
    const sz = Number(getWAttr(findDirectChild(rPr, "sz"), "val") ?? 0);
    if (sz > 0) sizeCounts.set(sz / 2, (sizeCounts.get(sz / 2) ?? 0) + 1);
    const col = getWAttr(findDirectChild(rPr, "color"), "val");
    if (
      col &&
      col.toLowerCase() !== "000000" &&
      col.toLowerCase() !== "auto" &&
      col.toUpperCase() !== "FFFFFF"
    ) {
      nonBlackRuns++;
    }
  }

  const detectedFonts = [...fontCounts.entries()]
    .sort((a, b) => b[1] - a[1])
    .map(([name]) => name);

  const fontOk =
    detectedFonts.length > 0 &&
    detectedFonts.every(
      (f) => f.toLowerCase() === rule.fontFamily.toLowerCase()
    );
  if (fontOk) {
    passedChecks++;
  } else {
    issues.push({
      id: "font-family",
      category: "font",
      severity: "error",
      title: `Jenis font belum seragam (${rule.fontFamily})`,
      detail: `Ditemukan font: ${detectedFonts.slice(0, 4).join(", ") || "Default"}.`,
      autoFixable: true,
    });
  }

  const dominantSize =
    [...sizeCounts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 0;
  if (dominantSize === rule.fontSizePt && nonBlackRuns === 0) {
    passedChecks++;
  } else {
    issues.push({
      id: "font-size-color",
      category: "font",
      severity: dominantSize !== rule.fontSizePt ? "error" : "warning",
      title: "Ukuran font isi atau warna teks belum konsisten",
      detail: `Dominan ${dominantSize || "?"}pt (target ${rule.fontSizePt}pt)${
        nonBlackRuns > 0 ? `, terdapat ${nonBlackRuns} teks berwarna/abu-abu.` : "."
      }`,
      autoFixable: true,
    });
  }

  // 6, 7, 8. Spasi Baris, Heading Hierarchy, & Alignment/Struktur
  const paragraphs = doc.getElementsByTagNameNS(W_NS, "p");
  const spCounts = new Map<number, number>();
  const headingCounts = { h1: 0, h2: 0, h3: 0 };
  let headingIssues = 0;
  let badAlignCount = 0;
  let prevWasBabOnly = false;
  let nonEmptyCount = 0;

  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    if (isInsideTable(p)) continue;
    const txt = getParagraphText(p);
    if (!txt || isHiddenTocAnchor(p, txt)) continue;
    nonEmptyCount++;

    const pPr = findDirectChild(p, "pPr");
    const pStyleVal =
      getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    const jcVal =
      getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val") ?? "";
    const sp = pPr ? findDirectChild(pPr, "spacing") : null;
    const lineVal = Number(getWAttr(sp, "line") ?? 0);
    if (lineVal > 0) {
      const mult = Number((lineVal / 240).toFixed(2));
      spCounts.set(mult, (spCounts.get(mult) ?? 0) + 1);
    }

    const hLvl = detectHeadingLevel(pStyleVal, txt, prevWasBabOnly);
    prevWasBabOnly = hLvl === 1 && BAB_ONLY_RE.test(txt);

    if (hLvl === 1) {
      headingCounts.h1++;
      if (jcVal !== "center" || txt !== txt.toUpperCase()) headingIssues++;
    } else if (hLvl === 2) {
      headingCounts.h2++;
      if (jcVal && jcVal !== "left") headingIssues++;
    } else if (hLvl === 3 || hLvl === 4) {
      headingCounts.h3++;
      if (jcVal && jcVal !== "left") headingIssues++;
    } else if (txt.length >= 70) {
      const expectedAlign = rule.justifyBody ? "both" : "left";
      if (jcVal !== expectedAlign) badAlignCount++;
    }
  }

  const dominantSpacing =
    [...spCounts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 0;
  if (Math.abs(dominantSpacing - rule.lineSpacing) <= 0.1) {
    passedChecks++;
  } else {
    issues.push({
      id: "line-spacing",
      category: "spacing",
      severity: "error",
      title: `Spasi baris belum sesuai (${rule.lineSpacing}x)`,
      detail: `Spasi dominan terdeteksi ${dominantSpacing || "?"}x.`,
      autoFixable: true,
    });
  }

  if (headingIssues === 0) {
    passedChecks++;
  } else {
    issues.push({
      id: "headings",
      category: "heading",
      severity: "warning",
      title: `${headingIssues} heading belum mengikuti hierarki standar`,
      detail:
        "H1 huruf besar + bold + tengah; H2 rata kiri + bold; H3 menjorok + bold; H4 menjorok + tidak bold.",
      autoFixable: true,
    });
  }

  if (badAlignCount === 0) {
    passedChecks++;
  } else {
    issues.push({
      id: "alignment",
      category: "alignment",
      severity: "warning",
      title: `${badAlignCount} paragraf isi belum rata ${
        rule.justifyBody ? "kiri-kanan (Justify)" : "kiri"
      }`,
      detail: "Auto-Fix akan menyeragamkan perataan paragraf, list, tabel, dan Daftar Pustaka.",
      autoFixable: true,
    });
  }

  const score = Math.round((passedChecks / totalChecks) * 100);

  return {
    fileName: file.name,
    score,
    totalChecks,
    passedChecks,
    issues,
    stats: {
      paragraphCount: nonEmptyCount,
      sectionCount: sectPrs.length,
      detectedPaper,
      detectedColumns,
      detectedMarginsCm,
      detectedFonts: detectedFonts.slice(0, 6),
      headingCounts,
    },
  };
}

export async function autoFixDocx(
  file: File,
  rule: FormatRule
): Promise<Blob> {
  const zip = await JSZip.loadAsync(file);
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  const doc = parser.parseFromString(
    await docFile.async("text"),
    "application/xml"
  );

  const isTwoColumn = rule.columns === 2;
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) throw new Error("Struktur <w:body> tidak ditemukan.");

  // 1. Ukuran Kertas, Margin, dan Kolom pada setiap <w:sectPr> dengan urutan OOXML yang valid
  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const paperW = rule.paper === "Letter" ? 12240 : 11906;
  const paperH = rule.paper === "Letter" ? 15840 : 16838;
  const colGapTwip = cmToTwip(rule.columnGapCm ?? (isTwoColumn ? 0.64 : 1.27));

  for (let s = 0; s < sectPrs.length; s++) {
    const sectPr = sectPrs[s];
    const pgSz = getOrCreateOrderedChild(doc, sectPr, "pgSz", SECTPR_SEQUENCE);
    setWAttr(pgSz, "w", String(paperW));
    setWAttr(pgSz, "h", String(paperH));

    const pgMar = getOrCreateOrderedChild(doc, sectPr, "pgMar", SECTPR_SEQUENCE);
    setWAttr(pgMar, "top", String(cmToTwip(rule.marginsCm.top)));
    setWAttr(pgMar, "bottom", String(cmToTwip(rule.marginsCm.bottom)));
    setWAttr(pgMar, "left", String(cmToTwip(rule.marginsCm.left)));
    setWAttr(pgMar, "right", String(cmToTwip(rule.marginsCm.right)));

    const isFrontMatterSection = sectPrs.length > 1 && s === 0;
    const targetCols = isFrontMatterSection ? 1 : rule.columns;
    const cols = getOrCreateOrderedChild(doc, sectPr, "cols", SECTPR_SEQUENCE);
    setWAttr(cols, "num", String(targetCols));
    setWAttr(cols, "space", String(colGapTwip));
  }

  // 2. Kumpulkan child langsung dari <w:body>
  const bodyChildren: Element[] = [];
  for (let i = 0; i < body.childNodes.length; i++) {
    if (body.childNodes[i].nodeType === 1) {
      bodyChildren.push(body.childNodes[i] as Element);
    }
  }

  // Cover berhenti di heading front-matter / BAB / Heading1 TERLIHAT pertama
  // (JANGAN berhenti di anchor tersembunyi "HALAMAN JUDUL" berwarna putih!)
  let coverEndIdx = 0;
  for (let i = 0; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];
    if (el.localName !== "p") continue;
    const txt = getParagraphText(el);
    if (!txt || isHiddenTocAnchor(el, txt)) continue;
    const pPr = findDirectChild(el, "pPr");
    const pStyle = getWAttr(
      pPr ? findDirectChild(pPr, "pStyle") : null,
      "val"
    );
    if (FRONT_MATTER_RE.test(txt) || pStyle === "Heading1") {
      coverEndIdx = i;
      break;
    }
  }

  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
  const h2HalfPt = Math.round(rule.headings.h2Pt * 2);
  const h3HalfPt = Math.round(rule.headings.h3Pt * 2);
  const lineTwip = Math.round(rule.lineSpacing * 240);
  const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
  const firstLineTwip = cmToTwip(rule.firstLineIndentCm);
  const bodyAlign = rule.justifyBody ? "both" : "left";

  let inBibliography = false;
  let inFrontMatter = false;
  let prevWasBabOnly = false;
  let currentSectionLeftIndent = 0;
  const emptyToRemove: Element[] = [];

  for (let i = 0; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];

    // Tabel di halaman cover jangan dikasih border/shading baru
    if (el.localName === "tbl") {
      if (i < coverEndIdx) {
        normalizeCoverTable(doc, el, font);
      } else {
        normalizeTable(doc, el, font, isTwoColumn);
      }
      prevWasBabOnly = false;
      continue;
    }
    if (el.localName !== "p") continue;

    const rawTxt = getParagraphText(el);

    // Jangan sentuh anchor TOC tersembunyi (seperti "HALAMAN JUDUL" putih #FFFFFF)
    if (rawTxt && isHiddenTocAnchor(el, rawTxt)) {
      continue;
    }

    cleanSpacesInParagraph(el);
    const txt = getParagraphText(el);
    const pPr = getOrCreateFirstChild(doc, el, "pPr");
    const pStyleVal =
      getWAttr(findDirectChild(pPr, "pStyle"), "val") ?? "";

    // A. Halaman Cover: rapikan jadi center, hitam, font konsisten, tetap jaga gambar/logo
    if (i < coverEndIdx) {
      if (!txt) continue;
      setAlignment(doc, pPr, "center");
      removeDirectChildren(pPr, "ind");
      setSpacing(doc, pPr, 300, 0, 120);

      const hasColon = txt.includes(":");
      const isSubtitle = /^disusun untuk/i.test(txt);
      const isCoverHeading =
        !hasColon && txt === txt.toUpperCase() && /[A-Z]{3,}/.test(txt);

      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: isCoverHeading ? Math.max(h1HalfPt, 28) : undefined,
        color: "000000",
        bold: isCoverHeading ? true : undefined,
        italic: isSubtitle ? true : undefined,
      });
      continue;
    }

    // B. Hapus paragraf kosong liar di luar cover, KECUALI yang menyimpan break, gambar, atau section break (<w:sectPr>)
    if (!txt) {
      const hasProtectedChild =
        el.getElementsByTagNameNS(W_NS, "br").length > 0 ||
        el.getElementsByTagNameNS(W_NS, "drawing").length > 0 ||
        el.getElementsByTagNameNS(W_NS, "sectPr").length > 0;
      if (!hasProtectedChild) emptyToRemove.push(el);
      continue;
    }

    // C. Proteksi Daftar Isi (TOC dot-leader / TOC style)
    if (TOC_DOTS_RE.test(txt) || /^toc/i.test(pStyleVal)) {
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
      });
      continue;
    }

    // D. Hierarki Heading 1–4 + update currentSectionLeftIndent untuk paragraf di bawahnya
    const headingLevel = detectHeadingLevel(pStyleVal, txt, prevWasBabOnly);

    if (headingLevel === 1) {
      currentSectionLeftIndent = 0;

      if (/^(DAFTAR PUSTAKA|REFERENCES|BIBLIOGRAPHY)\b/i.test(txt)) {
        inBibliography = true;
        inFrontMatter = false;
      } else if (/^(KATA PENGANTAR|ABSTRAK|ABSTRACT)\b/i.test(txt)) {
        inFrontMatter = true;
        inBibliography = false;
      } else {
        inBibliography = false;
        inFrontMatter = false;
      }

      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading1");
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);

      if (!isTwoColumn && !prevWasBabOnly && i > 0) {
        getOrCreateOrderedChild(doc, pPr, "pageBreakBefore", PPR_SEQUENCE);
      } else {
        removeDirectChildren(pPr, "pageBreakBefore");
      }

      setSpacing(doc, pPr, lineTwip, 0, BAB_ONLY_RE.test(txt) ? 60 : 240);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, "center");

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "0");

      uppercaseParagraphText(el);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: h1HalfPt,
        color: "000000",
        bold: true,
        italic: false,
        caps: true,
      });

      prevWasBabOnly = BAB_ONLY_RE.test(txt);
      continue;
    }

    prevWasBabOnly = false;

    if (headingLevel === 2 || headingLevel === 3 || headingLevel === 4) {
      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", `Heading${headingLevel}`);
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      removeDirectChildren(pPr, "pageBreakBefore");

      const leftIndent =
        headingLevel === 2 ? 0 : headingLevel === 3 ? 340 : 680;
      currentSectionLeftIndent = leftIndent;

      const isBold = headingLevel !== 4;
      const headingSize = headingLevel === 2 ? h2HalfPt : h3HalfPt;

      setSpacing(
        doc,
        pPr,
        lineTwip,
        headingLevel === 2 ? 200 : 140,
        headingLevel === 2 ? 100 : 80
      );
      setIndent(doc, pPr, { left: leftIndent, firstLine: 0 });
      setAlignment(doc, pPr, "left");

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", String(headingLevel - 1));

      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: headingSize,
        color: "000000",
        bold: isBold,
        italic: false,
        caps: false,
      });
      continue;
    }

    // E. Daftar Pustaka / References (hanging indent 1.27 cm)
    if (inBibliography) {
      removeDirectChildren(pPr, "pageBreakBefore");
      const bibLine = rule.lineSpacing >= 2 ? 480 : 276;
      setSpacing(doc, pPr, bibLine, 0, 120);
      setIndent(doc, pPr, { left: 720, hanging: 720 });
      setAlignment(doc, pPr, bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // F. Caption Tabel / Gambar
    if (CAPTION_RE.test(txt)) {
      setSpacing(doc, pPr, 276, 120, 80);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, "center");
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: Math.max(16, bodyHalfPt - 2),
        color: "000000",
        bold: true,
        italic: false,
        caps: false,
      });
      continue;
    }

    // G. Blok tanda tangan di Kata Pengantar
    if (inFrontMatter && SIGNATURE_RE.test(txt)) {
      setSpacing(doc, pPr, lineTwip, txt.includes(",") ? 240 : 480, 0);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, "right");
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // H. List bawaan Word & list manual (menjorok relatif terhadap heading induknya, jaga bold/italic inline)
    const isNativeList =
      findDirectChild(pPr, "numPr") !== null || /list/i.test(pStyleVal);
    const isManualList = MANUAL_LIST_RE.test(txt);

    if (isNativeList || isManualList) {
      setSpacing(doc, pPr, lineTwip, 0, 60);
      setIndent(doc, pPr, {
        left: currentSectionLeftIndent + 720,
        hanging: 360,
      });
      setAlignment(doc, pPr, bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // I. Paragraf isi standar (mengikuti posisi kiri heading induknya + firstLine, jaga bold/italic inline)
    setSpacing(doc, pPr, lineTwip, 0, spaceAfterTwip);
    setIndent(doc, pPr, {
      left: currentSectionLeftIndent,
      firstLine: firstLineTwip,
    });
    setAlignment(doc, pPr, bodyAlign);
    applyRunFormatting(doc, el, {
      font,
      sizeHalfPt: bodyHalfPt,
      color: "000000",
      caps: false,
    });
  }

  for (const emptyP of emptyToRemove) {
    if (emptyP.parentNode === body) {
      body.removeChild(emptyP);
    }
  }

  zip.file("word/document.xml", serializer.serializeToString(doc));

  const stylesFile = zip.file("word/styles.xml");
  if (stylesFile) {
    const stylesDoc = parser.parseFromString(
      await stylesFile.async("text"),
      "application/xml"
    );
    syncStylesXml(stylesDoc, rule);
    zip.file("word/styles.xml", serializer.serializeToString(stylesDoc));
  }

  return await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
}

export const fixDocx = autoFixDocx;