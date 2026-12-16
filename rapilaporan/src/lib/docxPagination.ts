import JSZip from "jszip";
import type { FormatRule } from "@/types/format";
import {
  W_NS,
  findDirectChild,
  findDirectChildren,
  getParagraphText,
  getWAttr,
} from "./ooxml";

const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TWIP_TO_MM = 25.4 / 1440;
const DEFAULT_FOOTER_DISTANCE_MM = 720 * TWIP_TO_MM; // 12.7 mm (0.5 in)
const A4_PORTRAIT_WIDTH_MM = 210;
const A4_PORTRAIT_HEIGHT_MM = 297;

export interface DocxHeaderFooterStyleMeta {
  hasPageField: boolean;
  hasNonPageText: boolean;
  align: "left" | "center" | "right";
  fontFamily: string | null;
  fontSizePt: number | null;
}

export interface DocxSectionPaginationRule {
  sectionIndex: number;
  sectionBreakType: string;
  orientation: "portrait" | "landscape";
  pageWidthMm: number;
  pageHeightMm: number;
  titlePg: boolean;
  pgNumFmt: string | null;
  pgNumStart: number | null;
  footerDistanceMm: number;
  headerDistanceMm: number;
  topMarginMm: number;
  bottomMarginMm: number;
  leftMarginMm: number;
  rightMarginMm: number;
  defaultFooter: DocxHeaderFooterStyleMeta | null;
  firstFooter: DocxHeaderFooterStyleMeta | null;
  defaultHeader: DocxHeaderFooterStyleMeta | null;
  firstHeader: DocxHeaderFooterStyleMeta | null;
}

export interface DocxParagraphSectionAnchor {
  textNorm: string;
  sectionIndex: number;
  isTocEntry?: boolean;
  isChapterOneHeading?: boolean;
  kind?: "p" | "tbl";
  headerRowCount?: number;
  keepNext?: boolean;
  pageBreakBefore?: boolean;
}

export interface SectionPageGeometry {
  orientation: "portrait" | "landscape";
  pageWidthMm: number;
  pageHeightMm: number;
  topMarginMm: number;
  bottomMarginMm: number;
  effectiveTopMarginMm: number;
  effectiveBottomMarginMm: number;
  leftMarginMm: number;
  rightMarginMm: number;
  contentWidthMm: number;
  contentHeightMm: number;
  footerDistanceMm: number;
  headerDistanceMm: number;
  footerBottomOffsetMm: number;
  headerTopOffsetMm: number;
}

export interface DocxTocTabSpec {
  textNorm: string;
  posPt: number;
  align: "left" | "center" | "right";
  leader: "dot" | "hyphen" | "underscore" | "none";
}

export interface DocxPaginationPlan {
  sections: DocxSectionPaginationRule[];
  paragraphAnchors: DocxParagraphSectionAnchor[];
  tocTabs: DocxTocTabSpec[];
  hasAnyPageNumbering: boolean;
}

export interface RenderedPageDescriptor {
  sectionIndex: number;
  isContinuationOfPreviousPage?: boolean;
  hasBodyChapterStart?: boolean;
}

export interface ComputedPageNumberPlacement {
  label: string;
  sectionIndex: number;
  placement: "footer" | "header" | "none";
  align: "left" | "center" | "right";
  fontFamily: string;
  fontSizePt: number;
  footerDistanceMm: number;
  headerDistanceMm: number;
  leftMarginMm: number;
  rightMarginMm: number;
}

/**
 * Formats a 1-based page number according to OOXML `w:pgNumType/@w:fmt`.
 */
export function formatDocxPageNumber(value: number, format: string): string {
  const safeVal = Math.max(1, Math.trunc(value));
  if (format === "upperRoman" || format === "lowerRoman") {
    const numerals: Array<[number, string]> = [
      [1000, "M"],
      [900, "CM"],
      [500, "D"],
      [400, "CD"],
      [100, "C"],
      [90, "XC"],
      [50, "L"],
      [40, "XL"],
      [10, "X"],
      [9, "IX"],
      [5, "V"],
      [4, "IV"],
      [1, "I"],
    ];
    let remaining = safeVal;
    let roman = "";
    for (const [amount, numeral] of numerals) {
      while (remaining >= amount) {
        roman += numeral;
        remaining -= amount;
      }
    }
    return format === "lowerRoman" ? roman.toLowerCase() : roman;
  }
  if (format === "upperLetter" || format === "lowerLetter") {
    let remaining = safeVal;
    let letters = "";
    while (remaining > 0) {
      remaining--;
      letters = String.fromCharCode(65 + (remaining % 26)) + letters;
      remaining = Math.floor(remaining / 26);
    }
    return format === "lowerLetter" ? letters.toLowerCase() : letters;
  }
  return format === "decimalZero" && safeVal < 10 ? `0${safeVal}` : String(safeVal);
}

/**
 * Maps Word font families to jsPDF's built-in standard font identifiers.
 */
export function mapDocxFontToJsPdf(fontFamily: string | null | undefined): "times" | "helvetica" | "courier" {
  const lower = (fontFamily ?? "").toLowerCase();
  if (lower.includes("courier") || lower.includes("consolas") || lower.includes("mono")) {
    return "courier";
  }
  if (
    lower.includes("arial") ||
    lower.includes("calibri") ||
    lower.includes("helvetica") ||
    lower.includes("segoe") ||
    lower.includes("sans") ||
    lower.includes("verdana") ||
    lower.includes("tahoma")
  ) {
    return "helvetica";
  }
  return "times";
}

function normalizeTextForMatch(raw: string): string {
  return raw.replace(/\s+/g, " ").trim();
}

function mapJcToAlign(
  jcVal: string | null,
  fallback: "left" | "center" | "right"
): "left" | "center" | "right" {
  switch ((jcVal ?? "").toLowerCase()) {
    case "center":
      return "center";
    case "right":
    case "end":
      return "right";
    case "left":
    case "start":
    case "both":
      return "left";
    default:
      return fallback;
  }
}

function normalizePartTarget(target: string): string {
  const cleaned = target.replace(/^\/+/, "");
  return cleaned.startsWith("word/") ? cleaned : `word/${cleaned}`;
}

function inspectHeaderFooterPartXml(
  xmlDoc: Document,
  kind: "header" | "footer",
  defaultFontFamily: string | null,
  defaultFontSizePt: number | null
): DocxHeaderFooterStyleMeta {
  let hasPageField = false;
  const instrs = xmlDoc.getElementsByTagNameNS(W_NS, "instrText");
  for (let i = 0; i < instrs.length; i++) {
    if (/\bPAGE\b/i.test(instrs[i].textContent ?? "")) {
      hasPageField = true;
      break;
    }
  }
  if (!hasPageField) {
    const flds = xmlDoc.getElementsByTagNameNS(W_NS, "fldSimple");
    for (let i = 0; i < flds.length; i++) {
      if (/\bPAGE\b/i.test(getWAttr(flds[i], "instr") ?? "")) {
        hasPageField = true;
        break;
      }
    }
  }

  let hasNonPageText = false;
  let align: "left" | "center" | "right" = kind === "header" ? "right" : "center";
  let fontFamily = defaultFontFamily;
  let fontSizePt = defaultFontSizePt;

  const paras = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let pIdx = 0; pIdx < paras.length; pIdx++) {
    const p = paras[pIdx];
    const pPr = findDirectChild(p, "pPr");
    const jc = pPr ? findDirectChild(pPr, "jc") : null;
    if (jc) {
      align = mapJcToAlign(getWAttr(jc, "val"), align);
    }

    let inField = false;
    let passedSeparate = false;
    const childNodes = Array.from(p.childNodes);
    for (const child of childNodes) {
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      if (el.localName === "r") {
        const fc = findDirectChild(el, "fldChar");
        if (fc) {
          const fcType = getWAttr(fc, "fldCharType");
          if (fcType === "begin") {
            inField = true;
            passedSeparate = false;
          } else if (fcType === "separate") {
            passedSeparate = true;
          } else if (fcType === "end") {
            inField = false;
            passedSeparate = false;
          }
          continue;
        }
        if (findDirectChild(el, "instrText")) continue;

        const rPr = findDirectChild(el, "rPr");
        if (rPr) {
          const rFonts = findDirectChild(rPr, "rFonts");
          const ascii = rFonts ? getWAttr(rFonts, "ascii") ?? getWAttr(rFonts, "hAnsi") : null;
          if (ascii) fontFamily = ascii;
          const sz = findDirectChild(rPr, "sz");
          const szVal = sz ? Number(getWAttr(sz, "val") ?? 0) : 0;
          if (szVal > 0) fontSizePt = szVal / 2;
        }

        const tNodes = findDirectChildren(el, "t");
        const runText = tNodes.map((t) => t.textContent ?? "").join("").trim();
        if (runText && !(inField && passedSeparate) && !/^(?:\d+|[ivxlcdm]+)$/i.test(runText)) {
          hasNonPageText = true;
        }
      } else if (el.localName === "fldSimple") {
        const runs = findDirectChildren(el, "r");
        for (const r of runs) {
          const rPr = findDirectChild(r, "rPr");
          const rFonts = rPr ? findDirectChild(rPr, "rFonts") : null;
          const ascii = rFonts ? getWAttr(rFonts, "ascii") ?? getWAttr(rFonts, "hAnsi") : null;
          if (ascii) fontFamily = ascii;
          const sz = rPr ? findDirectChild(rPr, "sz") : null;
          const szVal = sz ? Number(getWAttr(sz, "val") ?? 0) : 0;
          if (szVal > 0) fontSizePt = szVal / 2;
        }
      }
    }
  }

  return {
    hasPageField,
    hasNonPageText,
    align,
    fontFamily,
    fontSizePt,
  };
}

function parseStyleDefaults(stylesXml: Document | null): {
  fontFamily: string | null;
  fontSizePt: number | null;
  styleTabsById: Map<string, Element>;
} {
  let fontFamily: string | null = null;
  let fontSizePt: number | null = null;
  const styleTabsById = new Map<string, Element>();
  if (!stylesXml) return { fontFamily, fontSizePt, styleTabsById };

  const docDefaults = stylesXml.getElementsByTagNameNS(W_NS, "docDefaults")[0];
  if (docDefaults) {
    const rFonts = docDefaults.getElementsByTagNameNS(W_NS, "rFonts")[0];
    fontFamily = rFonts ? getWAttr(rFonts, "ascii") ?? getWAttr(rFonts, "hAnsi") : null;
    const sz = docDefaults.getElementsByTagNameNS(W_NS, "sz")[0];
    const szVal = sz ? Number(getWAttr(sz, "val") ?? 0) : 0;
    if (szVal > 0) fontSizePt = szVal / 2;
  }

  const styles = stylesXml.getElementsByTagNameNS(W_NS, "style");
  for (let i = 0; i < styles.length; i++) {
    const st = styles[i];
    const styleId = getWAttr(st, "styleId") ?? "";
    if (styleId === "Normal") {
      const rPr = findDirectChild(st, "rPr");
      const rFonts = rPr ? findDirectChild(rPr, "rFonts") : null;
      const ascii = rFonts ? getWAttr(rFonts, "ascii") ?? getWAttr(rFonts, "hAnsi") : null;
      if (ascii) fontFamily = ascii;
      const sz = rPr ? findDirectChild(rPr, "sz") : null;
      const szVal = sz ? Number(getWAttr(sz, "val") ?? 0) : 0;
      if (szVal > 0) fontSizePt = szVal / 2;
    }
    const pPr = findDirectChild(st, "pPr");
    const tabs = pPr ? findDirectChild(pPr, "tabs") : null;
    if (styleId && tabs) {
      styleTabsById.set(styleId, tabs);
    }
  }

  return { fontFamily, fontSizePt, styleTabsById };
}

function extractRightTabFromTabsEl(
  tabsEl: Element,
  textNorm: string
): DocxTocTabSpec | null {
  const tabNodes = findDirectChildren(tabsEl, "tab");
  for (let i = tabNodes.length - 1; i >= 0; i--) {
    const tVal = (getWAttr(tabNodes[i], "val") ?? "").toLowerCase();
    if (tVal === "right" || tVal === "center") {
      const posTwip = Number(getWAttr(tabNodes[i], "pos") ?? 0);
      if (posTwip <= 0) continue;
      const rawLeader = (getWAttr(tabNodes[i], "leader") ?? "none").toLowerCase();
      const leader: DocxTocTabSpec["leader"] =
        rawLeader === "dot" || rawLeader === "middledot"
          ? "dot"
          : rawLeader === "hyphen"
            ? "hyphen"
            : rawLeader === "underscore"
              ? "underscore"
              : "none";
      return {
        textNorm,
        posPt: posTwip / 20,
        align: tVal === "center" ? "center" : "right",
        leader,
      };
    }
  }
  return null;
}

function paragraphHasTabXml(p: Element): boolean {
  if (p.getElementsByTagNameNS(W_NS, "tab").length > 0) {
    // Pastikan <w:tab> berada di dalam <w:r> (bukan definisi <w:tabs>/<w:tab>)
    const runs = p.getElementsByTagNameNS(W_NS, "r");
    for (let i = 0; i < runs.length; i++) {
      if (findDirectChild(runs[i], "tab")) return true;
    }
  }
  const tNodes = p.getElementsByTagNameNS(W_NS, "t");
  for (let i = 0; i < tNodes.length; i++) {
    if ((tNodes[i].textContent ?? "").includes("\t")) return true;
  }
  return false;
}

const TOC_SECTION_HEADING_RE =
  /^(?:DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|SINGKATAN|SIMBOL|ISTILAH|GLOSARIUM)|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(?:FIGURES|TABLES))\b/i;
export const BODY_CHAPTER_ONE_HEADING_RE = /^\s*BAB\s+(?:I|1)\b/i;
const BODY_CHAPTER_ANY_HEADING_RE = /^\s*BAB\s+(?:[IVXLCDM]+|[1-9]\d*)\b/i;
export const TRAILING_PAGE_TOKEN_RE = /\s+(?:\d+|[ivxlcdm]+)\s*$/i;
const DOT_LEADER_PAGE_RE = /\.{3,}\s*(?:\d+|[ivxlcdm]+)\s*$/i;
const MAJOR_CHAPTER_TITLE_RE =
  /^(?:DAFTAR\s+PUSTAKA|LAMPIRAN(?:\s+[A-Z0-9]+)?|REFERENCES|BIBLIOGRAPHY|WORKS\s+CITED|BAB\s+(?:\d+|[IVXLCDM]+)(?:\s+.{1,45})?)$/i;
const MONOSPACE_FONT_RE =
  /consolas|courier|lucida\s*console|monaco|menlo|fira\s*code|jetbrains|source\s*code|monospace/i;

export function isMonospaceFontFamily(fontFamily: string | null | undefined): boolean {
  return Boolean(fontFamily && MONOSPACE_FONT_RE.test(fontFamily));
}

export function isMajorTitleText(textNorm: string): boolean {
  const clean = normalizeTextForMatch(textNorm);
  if (!clean || clean.length > 65) return false;
  if (TRAILING_PAGE_TOKEN_RE.test(clean) && !/^(?:BAB|LAMPIRAN)\s+(?:\d+|[IVX]+)$/i.test(clean)) {
    return false;
  }
  return MAJOR_CHAPTER_TITLE_RE.test(clean);
}

export function isTocZoneHeadingText(textNorm: string): boolean {
  return TOC_SECTION_HEADING_RE.test(normalizeTextForMatch(textNorm));
}

function compactTextForMatch(raw: string): string {
  return raw.replace(/\s+/g, "").trim();
}

function collectTableText(tbl: Element): string {
  const parts: string[] = [];
  const tNodes = tbl.getElementsByTagNameNS(W_NS, "t");
  for (let i = 0; i < tNodes.length; i++) {
    const val = tNodes[i].textContent ?? "";
    if (val) parts.push(val);
    if (parts.length >= 48) break;
  }
  return normalizeTextForMatch(parts.join(" "));
}

/**
 * Extracts exact section pagination rules (`<w:sectPr>` / `<w:pgNumType>` / `titlePg`),
 * paragraph-to-section anchors, and right-aligned TOC tab specs directly from a `.docx` archive.
 */
export async function extractDocxPaginationPlan(
  docxInput: Blob | ArrayBuffer | Uint8Array
): Promise<DocxPaginationPlan> {
  const buffer =
    docxInput instanceof Uint8Array || docxInput instanceof ArrayBuffer
      ? docxInput
      : await docxInput.arrayBuffer();
  const zip = await JSZip.loadAsync(buffer);
  const docPart = zip.file("word/document.xml");
  if (!docPart) {
    return {
      sections: [],
      paragraphAnchors: [],
      tocTabs: [],
      hasAnyPageNumbering: false,
    };
  }

  const parser = new DOMParser();
  const docXml = parser.parseFromString(await docPart.async("text"), "application/xml");
  const stylesPart = zip.file("word/styles.xml");
  const stylesXml = stylesPart
    ? parser.parseFromString(await stylesPart.async("text"), "application/xml")
    : null;
  const styleDefaults = parseStyleDefaults(stylesXml);

  const relMap = new Map<string, string>();
  const relsPart = zip.file("word/_rels/document.xml.rels");
  if (relsPart) {
    const relsXml = parser.parseFromString(await relsPart.async("text"), "application/xml");
    const rels = relsXml.getElementsByTagName("Relationship");
    for (let i = 0; i < rels.length; i++) {
      const id = rels[i].getAttribute("Id") ?? "";
      const target = rels[i].getAttribute("Target") ?? "";
      const type = rels[i].getAttribute("Type") ?? "";
      if (id && target && /\/(?:header|footer)$/i.test(type)) {
        relMap.set(id, normalizePartTarget(target));
      }
    }
  }

  const hfCache = new Map<string, DocxHeaderFooterStyleMeta>();
  const loadHfMeta = async (
    targetPath: string | undefined,
    kind: "header" | "footer"
  ): Promise<DocxHeaderFooterStyleMeta | null> => {
    if (!targetPath) return null;
    const cacheKey = `${kind}:${targetPath}`;
    if (hfCache.has(cacheKey)) return hfCache.get(cacheKey)!;
    const file = zip.file(targetPath);
    if (!file) return null;
    const xml = parser.parseFromString(await file.async("text"), "application/xml");
    const meta = inspectHeaderFooterPartXml(
      xml,
      kind,
      styleDefaults.fontFamily,
      styleDefaults.fontSizePt
    );
    hfCache.set(cacheKey, meta);
    return meta;
  };

  const parseSectPrRule = async (
    sectPr: Element,
    sectionIndex: number
  ): Promise<DocxSectionPaginationRule> => {
    const typeEl = findDirectChild(sectPr, "type");
    const sectionBreakType = (getWAttr(typeEl, "val") ?? "nextPage").toLowerCase();
    const titlePg = findDirectChild(sectPr, "titlePg") !== null;
    const pnt = findDirectChild(sectPr, "pgNumType");
    const pgNumFmt = pnt ? getWAttr(pnt, "fmt") : null;
    const startRaw = pnt ? getWAttr(pnt, "start") : null;
    const startParsed = startRaw !== null ? Number(startRaw) : NaN;
    const pgNumStart =
      Number.isFinite(startParsed) && startParsed >= 0 ? Math.trunc(startParsed) : null;

    const pgSz = findDirectChild(sectPr, "pgSz");
    const rawWTips = Number(getWAttr(pgSz, "w") ?? NaN);
    const rawHTips = Number(getWAttr(pgSz, "h") ?? NaN);
    const orientAttr = (getWAttr(pgSz, "orient") ?? "").toLowerCase();
    const hasValidW = Number.isFinite(rawWTips) && rawWTips > 0;
    const hasValidH = Number.isFinite(rawHTips) && rawHTips > 0;
    let pageWidthMm = hasValidW ? rawWTips * TWIP_TO_MM : A4_PORTRAIT_WIDTH_MM;
    let pageHeightMm = hasValidH ? rawHTips * TWIP_TO_MM : A4_PORTRAIT_HEIGHT_MM;
    const orientation: "portrait" | "landscape" =
      orientAttr === "landscape" || pageWidthMm > pageHeightMm * 1.05
        ? "landscape"
        : "portrait";
    if (orientation === "landscape" && pageWidthMm < pageHeightMm) {
      const swap = pageWidthMm;
      pageWidthMm = pageHeightMm;
      pageHeightMm = swap;
    }

    const pgMar = findDirectChild(sectPr, "pgMar");
    const footerTwips = Number(getWAttr(pgMar, "footer") ?? 720);
    const headerTwips = Number(getWAttr(pgMar, "header") ?? 720);
    const topTwips = Number(getWAttr(pgMar, "top") ?? 1701);
    const bottomTwips = Number(getWAttr(pgMar, "bottom") ?? 1701);
    const leftTwips = Number(getWAttr(pgMar, "left") ?? 1701);
    const rightTwips = Number(getWAttr(pgMar, "right") ?? 1701);

    let defaultFooter: DocxHeaderFooterStyleMeta | null = null;
    let firstFooter: DocxHeaderFooterStyleMeta | null = null;
    let defaultHeader: DocxHeaderFooterStyleMeta | null = null;
    let firstHeader: DocxHeaderFooterStyleMeta | null = null;

    for (const ref of findDirectChildren(sectPr, "footerReference")) {
      const refType = (getWAttr(ref, "type") ?? "default").toLowerCase();
      const rid = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
      const meta = await loadHfMeta(relMap.get(rid), "footer");
      if (refType === "first") firstFooter = meta;
      else if (refType === "default") defaultFooter = meta;
    }

    for (const ref of findDirectChildren(sectPr, "headerReference")) {
      const refType = (getWAttr(ref, "type") ?? "default").toLowerCase();
      const rid = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
      const meta = await loadHfMeta(relMap.get(rid), "header");
      if (refType === "first") firstHeader = meta;
      else if (refType === "default") defaultHeader = meta;
    }

    return {
      sectionIndex,
      sectionBreakType,
      orientation,
      pageWidthMm: Math.round(pageWidthMm * 100) / 100,
      pageHeightMm: Math.round(pageHeightMm * 100) / 100,
      titlePg,
      pgNumFmt,
      pgNumStart,
      footerDistanceMm:
        Number.isFinite(footerTwips) && footerTwips > 0
          ? footerTwips * TWIP_TO_MM
          : DEFAULT_FOOTER_DISTANCE_MM,
      headerDistanceMm:
        Number.isFinite(headerTwips) && headerTwips > 0
          ? headerTwips * TWIP_TO_MM
          : DEFAULT_FOOTER_DISTANCE_MM,
      topMarginMm:
        Number.isFinite(topTwips) && topTwips > 0 ? topTwips * TWIP_TO_MM : 30,
      bottomMarginMm:
        Number.isFinite(bottomTwips) && bottomTwips > 0 ? bottomTwips * TWIP_TO_MM : 30,
      leftMarginMm:
        Number.isFinite(leftTwips) && leftTwips > 0 ? leftTwips * TWIP_TO_MM : 30,
      rightMarginMm:
        Number.isFinite(rightTwips) && rightTwips > 0 ? rightTwips * TWIP_TO_MM : 30,
      defaultFooter,
      firstFooter,
      defaultHeader,
      firstHeader,
    };
  };

  const body = docXml.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    return {
      sections: [],
      paragraphAnchors: [],
      tocTabs: [],
      hasAnyPageNumbering: false,
    };
  }

  const sections: DocxSectionPaginationRule[] = [];
  const paragraphAnchors: DocxParagraphSectionAnchor[] = [];
  const tocTabs: DocxTocTabSpec[] = [];
  let currSect = 0;
  let inTocZone = false;

  // OOXML rule: <w:pPr><w:sectPr> applies strictly to the blocks preceding it (up to and
  // including that paragraph), while trailing <w:body><w:sectPr> defines the final section.
  const visitBodyContainer = async (container: Element): Promise<void> => {
    const childNodes = Array.from(container.childNodes);
    for (const node of childNodes) {
      if (node.nodeType !== 1) continue;
      const el = node as Element;

      if (el.localName === "p") {
        const pPr = findDirectChild(el, "pPr");
        const pStyleVal = pPr ? getWAttr(findDirectChild(pPr, "pStyle"), "val") ?? "" : "";
        const textNorm = normalizeTextForMatch(getParagraphText(el));
        if (textNorm) {
          const hasTab = paragraphHasTabXml(el);
          const hasHyperlink = el.getElementsByTagNameNS(W_NS, "hyperlink").length > 0;
          const isTocHeading = TOC_SECTION_HEADING_RE.test(textNorm);
          const isExplicitHeading =
            /^heading\s*1$/i.test(pStyleVal) ||
            getWAttr(pPr ? findDirectChild(pPr, "outlineLvl") : null, "val") === "0";

          if (isTocHeading) {
            inTocZone = true;
          } else if (
            inTocZone &&
            !hasTab &&
            !hasHyperlink &&
            !/^toc/i.test(pStyleVal) &&
            !DOT_LEADER_PAGE_RE.test(textNorm) &&
            (isExplicitHeading ||
              (BODY_CHAPTER_ANY_HEADING_RE.test(textNorm) &&
                !TRAILING_PAGE_TOKEN_RE.test(textNorm)))
          ) {
            inTocZone = false;
          }

          const hasTocFormatting =
            hasTab ||
            hasHyperlink ||
            /^toc/i.test(pStyleVal) ||
            DOT_LEADER_PAGE_RE.test(textNorm) ||
            (inTocZone &&
              !isTocHeading &&
              TRAILING_PAGE_TOKEN_RE.test(textNorm) &&
              /[A-Za-z].*\s+(?:\d+|[ivxlcdm]+)\s*$/i.test(textNorm));

          const isChapterOneHeading =
            !inTocZone &&
            !hasTocFormatting &&
            !isTocHeading &&
            BODY_CHAPTER_ONE_HEADING_RE.test(textNorm);
          const keepNext = pPr !== null && findDirectChild(pPr, "keepNext") !== null;
          const pageBreakBefore =
            (isTocHeading || (!inTocZone && !hasTocFormatting)) &&
            pPr !== null &&
            findDirectChild(pPr, "pageBreakBefore") !== null;

          paragraphAnchors.push({
            textNorm,
            sectionIndex: currSect,
            isTocEntry: hasTocFormatting,
            isChapterOneHeading,
            kind: "p",
            keepNext,
            pageBreakBefore,
          });

          if (hasTab) {
            const directTabs = pPr ? findDirectChild(pPr, "tabs") : null;
            const styleTabs = pStyleVal ? styleDefaults.styleTabsById.get(pStyleVal) ?? null : null;
            const tabSpec =
              (directTabs && extractRightTabFromTabsEl(directTabs, textNorm)) ||
              (styleTabs && extractRightTabFromTabsEl(styleTabs, textNorm));
            if (tabSpec) tocTabs.push(tabSpec);
          }
        }
        const sectPr = pPr ? findDirectChild(pPr, "sectPr") : null;
        if (sectPr) {
          sections.push(await parseSectPrRule(sectPr, currSect));
          currSect++;
          inTocZone = false;
        }
      } else if (el.localName === "tbl") {
        const tblText = collectTableText(el);
        const rows = findDirectChildren(el, "tr");
        let headerRowCount = 0;
        for (const tr of rows) {
          const trPr = findDirectChild(tr, "trPr");
          if (trPr && findDirectChild(trPr, "tblHeader") !== null) {
            headerRowCount++;
          } else {
            break;
          }
        }
        if (tblText || headerRowCount > 0) {
          paragraphAnchors.push({
            textNorm: tblText || "TABLE",
            sectionIndex: currSect,
            isTocEntry: inTocZone,
            kind: "tbl",
            headerRowCount,
          });
        }
      } else if (el.localName === "sdt") {
        const sdtContent = findDirectChild(el, "sdtContent");
        if (sdtContent) {
          await visitBodyContainer(sdtContent);
        }
      }
    }
  };

  await visitBodyContainer(body);

  const finalSectPr = findDirectChild(body, "sectPr");
  if (finalSectPr) {
    sections.push(await parseSectPrRule(finalSectPr, currSect));
  }

  // Pastikan anchor di dalam section front-matter / lowerRoman tidak pernah ditandai sebagai BAB I body
  let sawRomanTmp = false;
  let firstBodyDecTmp = -1;
  for (let i = 0; i < sections.length; i++) {
    const s = sections[i];
    if (s.pgNumFmt === "lowerRoman" || s.pgNumFmt === "upperRoman") {
      sawRomanTmp = true;
    } else if (s.pgNumFmt === "decimal" && (sawRomanTmp || s.pgNumStart === 1)) {
      firstBodyDecTmp = i;
      break;
    }
  }
  if (firstBodyDecTmp >= 0) {
    for (const anchor of paragraphAnchors) {
      const secFmt = sections[anchor.sectionIndex]?.pgNumFmt;
      if (
        anchor.sectionIndex < firstBodyDecTmp ||
        secFmt === "lowerRoman" ||
        secFmt === "upperRoman"
      ) {
        anchor.isChapterOneHeading = false;
      }
    }
  }

  const hasAnyPageNumbering = sections.some(
    (s) =>
      Boolean(s.defaultFooter?.hasPageField) ||
      Boolean(s.firstFooter?.hasPageField) ||
      Boolean(s.defaultHeader?.hasPageField) ||
      Boolean(s.firstHeader?.hasPageField)
  );

  return {
    sections,
    paragraphAnchors,
    tocTabs,
    hasAnyPageNumbering,
  };
}

/**
 * Computes exact rendered page labels (`""`, `"ii"`, `"1"`, `"2"`, ...) and typography/margin placements
 * from parsed OOXML `<w:sectPr>` / `<w:pgNumType>` metadata.
 */
function resolveFallbackPageNumberPlacement(
  pn: NonNullable<FormatRule["pageNumbering"]>,
  activeFmt: string,
  hasBodyChapterStart?: boolean
): "footer" | "header" {
  if (pn.mode === "international" || pn.position === "top-right") {
    return "header";
  }
  if (pn.position === "chapter-bottom-else-top-right") {
    return activeFmt === "lowerRoman" || hasBodyChapterStart ? "footer" : "header";
  }
  return "footer";
}

export function computePageNumberPlacements(
  plan: DocxPaginationPlan,
  pages: RenderedPageDescriptor[],
  fallbackRule?: FormatRule
): ComputedPageNumberPlacement[] {
  const defaultFont = fallbackRule?.fontFamily ?? "Times New Roman";
  const defaultFontPt = fallbackRule?.fontSizePt ?? 12;
  const fallbackLeftMm = (fallbackRule?.marginsCm.left ?? 3) * 10;
  const fallbackRightMm = (fallbackRule?.marginsCm.right ?? 3) * 10;

  let activeFmt = "decimal";
  let pageCounter = 0;
  let lastSeenSection = -1;
  const seenSections = new Set<number>();

  return pages.map((page, idx) => {
    const secIdx =
      plan.sections.length > 0
        ? Math.min(Math.max(0, page.sectionIndex), plan.sections.length - 1)
        : 0;
    const secRule = plan.sections[secIdx] ?? null;

    const isFirstInSection = !page.isContinuationOfPreviousPage && !seenSections.has(secIdx);
    if (isFirstInSection) {
      // Warisi format/start dari section perantara yang tidak menghasilkan elemen halaman sendiri
      if (secIdx > lastSeenSection + 1) {
        for (let mid = lastSeenSection + 1; mid < secIdx; mid++) {
          const midRule = plan.sections[mid];
          if (midRule?.pgNumFmt) activeFmt = midRule.pgNumFmt;
          if (midRule && midRule.pgNumStart !== null && secRule?.pgNumStart === null) {
            pageCounter =
              secRule.sectionBreakType === "continuous"
                ? midRule.pgNumStart - 1
                : midRule.pgNumStart;
          }
          seenSections.add(mid);
        }
      }
      seenSections.add(secIdx);
      lastSeenSection = Math.max(lastSeenSection, secIdx);
      if (secRule?.pgNumFmt) {
        activeFmt = secRule.pgNumFmt;
      }
      if (secRule && secRule.pgNumStart !== null) {
        pageCounter = secRule.pgNumStart;
      } else {
        pageCounter++;
      }
    } else {
      pageCounter++;
    }

    if (!secRule) {
      if (!fallbackRule?.pageNumbering) {
        return {
          label: "",
          sectionIndex: secIdx,
          placement: "none",
          align: "center",
          fontFamily: defaultFont,
          fontSizePt: defaultFontPt,
          footerDistanceMm: DEFAULT_FOOTER_DISTANCE_MM,
          headerDistanceMm: DEFAULT_FOOTER_DISTANCE_MM,
          leftMarginMm: fallbackLeftMm,
          rightMarginMm: fallbackRightMm,
        };
      }
      if (page.hasBodyChapterStart && activeFmt !== "decimal") {
        activeFmt = "decimal";
        pageCounter = 1;
      } else if (idx === 0 || (!seenSections.has(0) && activeFmt === "decimal" && fallbackRule.pageNumbering.mode === "kampus")) {
        activeFmt = fallbackRule.pageNumbering.mode === "kampus" ? "lowerRoman" : "decimal";
      }
      const isSuppressFirst = fallbackRule.pageNumbering.suppressCover && idx === 0;
      const fallbackFmt =
        fallbackRule.pageNumbering.mode === "kampus" ? activeFmt : "decimal";
      const placement = resolveFallbackPageNumberPlacement(
        fallbackRule.pageNumbering,
        fallbackFmt,
        page.hasBodyChapterStart
      );
      return {
        label: isSuppressFirst ? "" : formatDocxPageNumber(pageCounter, fallbackFmt),
        sectionIndex: secIdx,
        placement: isSuppressFirst ? "none" : placement,
        align: placement === "header" ? "right" : "center",
        fontFamily: defaultFont,
        fontSizePt: defaultFontPt,
        footerDistanceMm: DEFAULT_FOOTER_DISTANCE_MM,
        headerDistanceMm: DEFAULT_FOOTER_DISTANCE_MM,
        leftMarginMm: fallbackLeftMm,
        rightMarginMm: fallbackRightMm,
      };
    }

    let placement: "footer" | "header" | "none" = "none";
    let styleMeta: DocxHeaderFooterStyleMeta | null = null;

    if (plan.hasAnyPageNumbering) {
      if (secRule.titlePg && isFirstInSection) {
        if (secRule.firstFooter?.hasPageField) {
          placement = "footer";
          styleMeta = secRule.firstFooter;
        } else if (secRule.firstHeader?.hasPageField) {
          placement = "header";
          styleMeta = secRule.firstHeader;
        }
      } else if (secRule.defaultFooter?.hasPageField) {
        placement = "footer";
        styleMeta = secRule.defaultFooter;
      } else if (secRule.defaultHeader?.hasPageField) {
        placement = "header";
        styleMeta = secRule.defaultHeader;
      }
    } else if (fallbackRule?.pageNumbering) {
      const suppressThis =
        Boolean(fallbackRule.pageNumbering.suppressCover) && secIdx === 0 && isFirstInSection;
      if (!suppressThis) {
        placement = resolveFallbackPageNumberPlacement(
          fallbackRule.pageNumbering,
          activeFmt,
          page.hasBodyChapterStart
        );
      }
    }

    const label =
      placement === "none" ? "" : formatDocxPageNumber(pageCounter, activeFmt);

    return {
      label,
      sectionIndex: secIdx,
      placement,
      align:
        styleMeta?.align ?? (placement === "header" ? "right" : "center"),
      fontFamily: styleMeta?.fontFamily ?? defaultFont,
      fontSizePt: styleMeta?.fontSizePt ?? defaultFontPt,
      footerDistanceMm: secRule.footerDistanceMm,
      headerDistanceMm: secRule.headerDistanceMm,
      leftMarginMm: secRule.leftMarginMm,
      rightMarginMm: secRule.rightMarginMm,
    };
  });
}

export interface RenderedSectionCandidate {
  textNorm: string;
  compactNorm: string;
  isTocLike: boolean;
  isChapterOneHeading: boolean;
  kind: "p" | "tbl";
}

function extractDomBlockTextWithBreaks(el: Element): string {
  const parts: string[] = [];
  const walk = (node: Node) => {
    if (node.nodeType === 3) {
      const val = node.nodeValue ?? node.textContent ?? "";
      if (val) parts.push(val.replace(/\u2003/g, " "));
      return;
    }
    if (node.nodeType !== 1) return;
    const tag = (node as Element).tagName.toUpperCase();
    if (tag === "BR") {
      parts.push(" ");
      return;
    }
    for (let i = 0; i < node.childNodes.length; i++) {
      walk(node.childNodes[i]);
    }
    if (tag === "TD" || tag === "TH" || tag === "P" || tag === "LI" || tag === "DIV") {
      parts.push(" ");
    }
  };
  walk(el);
  return normalizeTextForMatch(parts.join(""));
}

function hasAncestorTag(el: Element, stopAt: Element | null, tagUpperSet: Set<string>): boolean {
  let curr: Node | null = el;
  while (curr && curr.nodeType === 1) {
    const elem = curr as Element;
    if (tagUpperSet.has(elem.tagName.toUpperCase())) return true;
    if (curr === stopAt) break;
    curr = elem.parentNode;
  }
  return false;
}

function hasDescendantLinkOrLeader(el: Element): boolean {
  for (let i = 0; i < el.childNodes.length; i++) {
    const child = el.childNodes[i];
    if (child.nodeType !== 1) continue;
    const ce = child as Element;
    if (
      ce.tagName.toUpperCase() === "A" ||
      ce.getAttribute("data-docx-tab-leader") !== null ||
      hasDescendantLinkOrLeader(ce)
    ) {
      return true;
    }
  }
  return false;
}

function getDirectChildrenByTag(parent: Element, tagLower: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (child.nodeType === 1 && (child as Element).tagName.toLowerCase() === tagLower) {
      out.push(child as Element);
    }
  }
  return out;
}

function getFirstDescendantByTag(root: Element, tagLower: string): Element | null {
  for (let i = 0; i < root.childNodes.length; i++) {
    const child = root.childNodes[i];
    if (child.nodeType !== 1) continue;
    const elem = child as Element;
    if (elem.tagName.toLowerCase() === tagLower) return elem;
    const nested = getFirstDescendantByTag(elem, tagLower);
    if (nested) return nested;
  }
  return null;
}

function collectContentBlocks(root: Element): Element[] {
  const out: Element[] = [];
  const walk = (node: Element) => {
    const tag = node.tagName.toUpperCase();
    if (tag === "HEADER" || tag === "FOOTER") return;
    if (tag === "TABLE") {
      out.push(node);
      return;
    }
    if (tag === "P") {
      out.push(node);
    }
    for (let i = 0; i < node.childNodes.length; i++) {
      const child = node.childNodes[i];
      if (child.nodeType === 1) {
        walk(child as Element);
      }
    }
  };
  for (let i = 0; i < root.childNodes.length; i++) {
    const child = root.childNodes[i];
    if (child.nodeType === 1) {
      walk(child as Element);
    }
  }
  return out;
}

export function isDomElementTocLike(blk: Element, textNorm: string): boolean {
  if (
    blk.getAttribute("data-docx-toc-line") === "true" ||
    blk.getAttribute("data-docx-toc-entry") === "true" ||
    hasAncestorTag(blk, null, new Set(["A"])) ||
    hasDescendantLinkOrLeader(blk)
  ) {
    return true;
  }
  const className = (blk.getAttribute("class") ?? "").toString();
  if (/(?:^|[_\s-])toc\d*(?:$|[_\s-])/i.test(className)) return true;
  const rawText = blk.textContent ?? "";
  if (/(?:\t|\u2003)\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(rawText)) return true;
  return DOT_LEADER_PAGE_RE.test(textNorm);
}

function getSectionContentCandidates(sectionEl: Element): RenderedSectionCandidate[] {
  const out: RenderedSectionCandidate[] = [];
  const articles = getDirectChildrenByTag(sectionEl, "article");
  const roots = articles.length > 0 ? articles : [sectionEl];
  let inDomTocZone = false;

  for (const root of roots) {
    const blocks = collectContentBlocks(root);
    for (const blk of blocks) {
      if (hasAncestorTag(blk, sectionEl, new Set(["HEADER", "FOOTER"]))) continue;
      const textNorm = extractDomBlockTextWithBreaks(blk);
      if (!textNorm) continue;

      const kind: "p" | "tbl" = blk.tagName.toUpperCase() === "TABLE" ? "tbl" : "p";
      const explicitToc = isDomElementTocLike(blk, textNorm);
      const isTocHeading = kind === "p" && TOC_SECTION_HEADING_RE.test(textNorm);
      if (isTocHeading) {
        inDomTocZone = true;
      } else if (
        inDomTocZone &&
        kind === "p" &&
        !explicitToc &&
        BODY_CHAPTER_ANY_HEADING_RE.test(textNorm) &&
        !TRAILING_PAGE_TOKEN_RE.test(textNorm)
      ) {
        inDomTocZone = false;
      }

      const isTocLike =
        explicitToc ||
        (inDomTocZone &&
          kind === "p" &&
          !isTocHeading &&
          TRAILING_PAGE_TOKEN_RE.test(textNorm) &&
          /[A-Za-z].*\s+(?:\d+|[ivxlcdm]+)\s*$/i.test(textNorm));

      const isChapterOneHeading =
        kind === "p" &&
        !isTocLike &&
        !isTocHeading &&
        BODY_CHAPTER_ONE_HEADING_RE.test(textNorm);

      out.push({
        textNorm,
        compactNorm: compactTextForMatch(textNorm),
        isTocLike,
        isChapterOneHeading,
        kind,
      });
    }
  }
  return out;
}

export function doesCandidateMatchAnchor(
  cand: Pick<RenderedSectionCandidate, "textNorm" | "compactNorm" | "isTocLike" | "kind">,
  anchor: DocxParagraphSectionAnchor,
  minPrefixLen = 8
): boolean {
  if (anchor.isTocEntry !== undefined && cand.isTocLike !== anchor.isTocEntry) {
    return false;
  }
  if (anchor.textNorm === cand.textNorm) return true;
  if (
    (cand.kind === "tbl" || anchor.kind === "tbl") &&
    cand.compactNorm.length >= 4 &&
    compactTextForMatch(anchor.textNorm) === cand.compactNorm
  ) {
    return true;
  }
  if (cand.textNorm.length >= minPrefixLen && anchor.textNorm.length >= minPrefixLen) {
    return (
      anchor.textNorm.startsWith(cand.textNorm.slice(0, 28)) ||
      cand.textNorm.startsWith(anchor.textNorm.slice(0, 28))
    );
  }
  return false;
}

export function findFirstBodyDecimalSectionIndex(plan: DocxPaginationPlan): number {
  let sawRomanSection = false;
  for (let i = 0; i < plan.sections.length; i++) {
    const sec = plan.sections[i];
    if (sec.pgNumFmt === "lowerRoman" || sec.pgNumFmt === "upperRoman") {
      sawRomanSection = true;
      continue;
    }
    if (sec.pgNumFmt === "decimal" && (sawRomanSection || sec.pgNumStart === 1)) {
      return i;
    }
  }
  return -1;
}

export function renderedSectionHasBodyChapterOne(sectionEl: Element): boolean {
  return getSectionContentCandidates(sectionEl).some((c) => c.isChapterOneHeading);
}

/**
 * Maps rendered `docx-preview` `<section>` elements back to OOXML `<w:sectPr>` indices
 * by aligning block text anchors sequentially without truncating dense pages or false-matching TOC entries.
 */
export function mapRenderedSectionsToOoxmlIndex(
  renderedSections: Element[],
  plan: DocxPaginationPlan
): number[] {
  if (renderedSections.length === 0) return [];
  if (plan.sections.length <= 1) {
    return renderedSections.map(() => 0);
  }

  const anchors = plan.paragraphAnchors;
  const firstBodyDecimalIdx = findFirstBodyDecimalSectionIndex(plan);
  let anchorCursor = 0;
  let lastSectionIdx = 0;

  return renderedSections.map((secEl, secPos) => {
    const candidates = getSectionContentCandidates(secEl);
    let lastMatchSec: number | null = null;
    let scanCursor = anchorCursor;

    const nearLimit = Math.min(
      anchors.length,
      scanCursor + Math.max(40, candidates.length * 4)
    );
    for (const cand of candidates) {
      for (let i = scanCursor; i < nearLimit; i++) {
        if (doesCandidateMatchAnchor(cand, anchors[i])) {
          lastMatchSec = anchors[i].sectionIndex;
          scanCursor = i + 1;
          break;
        }
      }
    }

    // Recovery pass: jika anchorCursor tertinggal di halaman sebelumnya (>40 blok non-match),
    // cari maju ke sisa dokumen dengan kecocokan kuat dan perbarui scanCursor.
    if (lastMatchSec === null && candidates.length > 0 && anchorCursor < anchors.length) {
      let recoveryStart = -1;
      for (let cIdx = 0; cIdx < candidates.length; cIdx++) {
        const cand = candidates[cIdx];
        if (cand.textNorm.length < 6) continue;
        for (let i = anchorCursor; i < anchors.length; i++) {
          const anchor = anchors[i];
          if (doesCandidateMatchAnchor(cand, anchor, 12)) {
            recoveryStart = i;
            lastMatchSec = anchor.sectionIndex;
            scanCursor = i + 1;
            break;
          }
        }
        if (recoveryStart >= 0) {
          for (let k = cIdx + 1; k < candidates.length; k++) {
            const nextCand = candidates[k];
            const remLimit = Math.min(anchors.length, scanCursor + 30);
            for (let i = scanCursor; i < remLimit; i++) {
              if (doesCandidateMatchAnchor(nextCand, anchors[i])) {
                lastMatchSec = anchors[i].sectionIndex;
                scanCursor = i + 1;
                break;
              }
            }
          }
          break;
        }
      }
    }

    if (lastMatchSec !== null) {
      anchorCursor = scanCursor;
    }

    const hasBodyChapOne = candidates.some((c) => c.isChapterOneHeading);
    if (
      firstBodyDecimalIdx >= 0 &&
      hasBodyChapOne &&
      (lastMatchSec === null || lastMatchSec < firstBodyDecimalIdx)
    ) {
      lastMatchSec = firstBodyDecimalIdx;
      const firstBodyAnchorIdx = anchors.findIndex(
        (a, idx) => idx >= anchorCursor && a.sectionIndex >= firstBodyDecimalIdx
      );
      if (firstBodyAnchorIdx >= 0) {
        anchorCursor = firstBodyAnchorIdx + 1;
      }
    }

    if (lastMatchSec !== null) {
      lastSectionIdx = Math.max(lastSectionIdx, lastMatchSec);
      return lastSectionIdx;
    }

    // Fallback heuristik jika halaman hanya berisi gambar (mis. Cover bergambar / lampiran gambar)
    const footerEl = getFirstDescendantByTag(secEl, "footer");
    const headerEl = getFirstDescendantByTag(secEl, "header");
    const hasFooterOrHeader =
      Boolean((footerEl?.textContent ?? "").trim()) ||
      Boolean((headerEl?.textContent ?? "").trim());
    if (secPos === 0 && !hasFooterOrHeader && plan.sections[0]?.titlePg) {
      return 0;
    }
    return lastSectionIdx;
  });
}

function getFallbackPaperSizeMm(rule?: FormatRule): { width: number; height: number } {
  if (rule?.customPaperTwip) {
    return {
      width: (rule.customPaperTwip.w / 1440) * 25.4,
      height: (rule.customPaperTwip.h / 1440) * 25.4,
    };
  }
  return rule?.paper === "Letter"
    ? { width: 215.9, height: 279.4 }
    : { width: A4_PORTRAIT_WIDTH_MM, height: A4_PORTRAIT_HEIGHT_MM };
}

function clampMarginMm(val: number, fallback: number): number {
  if (!Number.isFinite(val) || val <= 0) return fallback;
  return Math.round(Math.min(55, Math.max(10, val)) * 100) / 100;
}

/**
 * Resolves exact symmetric page dimensions and margins for a section, guaranteeing
 * 100% content width and consistent top/bottom/left/right margins across all pages.
 */
export function resolveSectionPageGeometry(
  secRule: DocxSectionPaginationRule | null | undefined,
  fallbackRule?: FormatRule,
  placement: "footer" | "header" | "none" = "footer",
  fallbackLandscape = false
): SectionPageGeometry {
  const orientation: "portrait" | "landscape" =
    secRule?.orientation ?? (fallbackLandscape ? "landscape" : "portrait");
  const basePaper = getFallbackPaperSizeMm(fallbackRule);
  const rawW =
    secRule && secRule.pageWidthMm > 0
      ? secRule.pageWidthMm
      : orientation === "landscape"
        ? Math.max(basePaper.width, basePaper.height)
        : Math.min(basePaper.width, basePaper.height);
  const rawH =
    secRule && secRule.pageHeightMm > 0
      ? secRule.pageHeightMm
      : orientation === "landscape"
        ? Math.min(basePaper.width, basePaper.height)
        : Math.max(basePaper.width, basePaper.height);

  const pageWidthMm =
    orientation === "landscape" ? Math.max(rawW, rawH) : Math.min(rawW, rawH);
  const pageHeightMm =
    orientation === "landscape" ? Math.min(rawW, rawH) : Math.max(rawW, rawH);

  const defaultPortraitMargin = (fallbackRule?.marginsCm.top ?? 3) * 10;
  const fallbackSide = (fallbackRule?.marginsCm.left ?? 3) * 10;
  const fallbackRight = (fallbackRule?.marginsCm.right ?? 3) * 10;
  const fallbackBottom = (fallbackRule?.marginsCm.bottom ?? 3) * 10;

  const topMarginMm = clampMarginMm(secRule?.topMarginMm ?? defaultPortraitMargin, 30);
  const bottomMarginMm = clampMarginMm(secRule?.bottomMarginMm ?? fallbackBottom, 30);
  const leftMarginMm = clampMarginMm(secRule?.leftMarginMm ?? fallbackSide, 30);
  const rightMarginMm = clampMarginMm(secRule?.rightMarginMm ?? fallbackRight, 30);

  const footerDistanceMm =
    secRule && secRule.footerDistanceMm > 0
      ? Math.min(25, Math.max(7, secRule.footerDistanceMm))
      : DEFAULT_FOOTER_DISTANCE_MM;
  const headerDistanceMm =
    secRule && secRule.headerDistanceMm > 0
      ? Math.min(25, Math.max(7, secRule.headerDistanceMm))
      : DEFAULT_FOOTER_DISTANCE_MM;

  const effectiveBottomMarginMm =
    placement === "footer"
      ? Math.max(bottomMarginMm, footerDistanceMm + 8.5)
      : bottomMarginMm;
  const effectiveTopMarginMm =
    placement === "header"
      ? Math.max(topMarginMm, headerDistanceMm + 7.5)
      : topMarginMm;

  const footerBottomOffsetMm = Math.max(
    5,
    Math.min(footerDistanceMm, Math.max(5, effectiveBottomMarginMm - 7))
  );
  const headerTopOffsetMm = Math.max(
    5,
    Math.min(headerDistanceMm, Math.max(5, effectiveTopMarginMm - 7))
  );

  return {
    orientation,
    pageWidthMm: Math.round(pageWidthMm * 100) / 100,
    pageHeightMm: Math.round(pageHeightMm * 100) / 100,
    topMarginMm,
    bottomMarginMm,
    effectiveTopMarginMm: Math.round(effectiveTopMarginMm * 100) / 100,
    effectiveBottomMarginMm: Math.round(effectiveBottomMarginMm * 100) / 100,
    leftMarginMm,
    rightMarginMm,
    contentWidthMm: Math.round((pageWidthMm - leftMarginMm - rightMarginMm) * 100) / 100,
    contentHeightMm:
      Math.round((pageHeightMm - effectiveTopMarginMm - effectiveBottomMarginMm) * 100) / 100,
    footerDistanceMm,
    headerDistanceMm,
    footerBottomOffsetMm: Math.round(footerBottomOffsetMm * 100) / 100,
    headerTopOffsetMm: Math.round(headerTopOffsetMm * 100) / 100,
  };
}

/**
 * Returns true if `sectionIndex` belongs to front-matter (Cover / Roman sections prior to BAB I body).
 */
export function isFrontMatterSectionIndex(
  plan: DocxPaginationPlan,
  sectionIndex: number
): boolean {
  const sec = plan.sections[sectionIndex];
  if (sec && (sec.pgNumFmt === "lowerRoman" || sec.pgNumFmt === "upperRoman")) {
    return true;
  }
  const firstBodyIdx = findFirstBodyDecimalSectionIndex(plan);
  if (firstBodyIdx > 0 && sectionIndex < firstBodyIdx) {
    return true;
  }
  if (plan.sections.length > 1 && sectionIndex === 0 && sec?.titlePg) {
    return true;
  }
  return false;
}

/**
 * Determines whether a rendered DOM heading/block should force a page break before itself,
 * strictly blocking false chapter breaks inside front-matter sections and static/linked TOC zones.
 */
export function shouldForcePageBreakBeforeHeading(options: {
  textNorm: string;
  isTocOrLink: boolean;
  inFrontMatterSection: boolean;
  inTocZone: boolean;
  isHeadingOrBold: boolean;
  isCodeBlock?: boolean;
  fixedNum?: string;
  explicitBreakBefore?: boolean;
}): boolean {
  const {
    textNorm,
    isTocOrLink,
    inFrontMatterSection,
    inTocZone,
    isHeadingOrBold,
    isCodeBlock,
    fixedNum,
    explicitBreakBefore,
  } = options;

  const isTocSectionHead = TOC_SECTION_HEADING_RE.test(normalizeTextForMatch(textNorm));
  if (isCodeBlock || isTocOrLink || (inTocZone && !isTocSectionHead)) return false;

  const clean = normalizeTextForMatch(textNorm);
  if (clean && TRAILING_PAGE_TOKEN_RE.test(clean) && !/^(?:BAB|LAMPIRAN)\s+(?:\d+|[IVX]+)$/i.test(clean)) {
    return false;
  }
  if (explicitBreakBefore) return true;
  if (inFrontMatterSection) return false;
  if (!isHeadingOrBold) return false;
  if (/^\d+\.$/.test((fixedNum ?? "").trim())) return false;

  return isMajorTitleText(clean);
}

export interface PaginatableBlockInput {
  kind: "paragraph" | "heading" | "table" | "figure" | "caption" | "code" | "break";
  heightPx: number;
  marginTopPx: number;
  marginBottomPx: number;
  explicitBreakBefore?: boolean;
  keepNext?: boolean;
  keepWithPrevious?: boolean;
  tableHeaderHeightPx?: number;
  tableRowHeightsPx?: number[];
}

export interface PlannedPageItem {
  blockIndex: number;
  rowRange?: [number, number];
  includeTableHeader?: boolean;
}

export interface PlannedPageSlice {
  items: PlannedPageItem[];
}

/**
 * Pure block-aware pagination planner that packs whole blocks and table row ranges
 * into fixed-height content pages without shrinking content width or leaving orphaned headings.
 */
export function planPaginatedBlockGroups(
  blocks: PaginatableBlockInput[],
  maxContentHeightPx: number
): PlannedPageSlice[] {
  const safeMaxH = Math.max(40, maxContentHeightPx);
  const pages: PlannedPageSlice[] = [];
  let currentItems: PlannedPageItem[] = [];
  let usedHeight = 0;
  let prevMarginBottom = 0;

  const commitPage = () => {
    if (currentItems.length > 0) {
      pages.push({ items: currentItems });
      currentItems = [];
      usedHeight = 0;
      prevMarginBottom = 0;
    }
  };

  const collapsedGap = (topMargin: number): number =>
    currentItems.length === 0 ? 0 : Math.max(prevMarginBottom, topMargin);

  const measureTailHeight = (itemIdx: number, prevBottomBeforeTail: number): number => {
    const b = blocks[itemIdx];
    const gap = Math.max(prevBottomBeforeTail, b.marginTopPx);
    return gap + Math.max(0, b.heightPx);
  };

  for (let i = 0; i < blocks.length; i++) {
    const blk = blocks[i];
    if (blk.kind === "break") {
      commitPage();
      continue;
    }

    if (blk.explicitBreakBefore && currentItems.length > 0) {
      commitPage();
    }

    // Handle keepNext chains (headings attached to following heading / paragraph / table row 0)
    if (blk.keepNext && currentItems.length > 0) {
      let chainEnd = i;
      let chainHeight = measureTailHeight(i, prevMarginBottom);
      let chainBottom = blk.marginBottomPx;
      while (
        chainEnd + 1 < blocks.length &&
        blocks[chainEnd].keepNext &&
        !blocks[chainEnd + 1].explicitBreakBefore &&
        blocks[chainEnd + 1].kind !== "break"
      ) {
        const nextBlk = blocks[chainEnd + 1];
        if (!nextBlk.keepNext) break;
        chainHeight += measureTailHeight(chainEnd + 1, chainBottom);
        chainBottom = nextBlk.marginBottomPx;
        chainEnd++;
      }

      const followerIdx = chainEnd + 1;
      let minFollowerNeed = 0;
      if (followerIdx < blocks.length && blocks[followerIdx].kind !== "break") {
        const follower = blocks[followerIdx];
        const gap = Math.max(chainBottom, follower.marginTopPx);
        if (follower.kind === "table" && follower.tableRowHeightsPx?.length) {
          minFollowerNeed =
            gap + (follower.tableHeaderHeightPx ?? 0) + follower.tableRowHeightsPx[0];
        } else {
          minFollowerNeed =
            gap + (follower.heightPx > safeMaxH ? Math.min(44, follower.heightPx) : follower.heightPx);
        }
      }

      const totalKeepNeeded = chainHeight + minFollowerNeed;
      if (
        usedHeight + totalKeepNeeded > safeMaxH + 0.5 &&
        totalKeepNeeded <= safeMaxH + 0.5
      ) {
        commitPage();
      }
    }

    // Handle keepWithPrevious (e.g., figure caption staying attached to immediately preceding figure)
    if (blk.keepWithPrevious && currentItems.length > 0) {
      const gap = collapsedGap(blk.marginTopPx);
      if (usedHeight + gap + blk.heightPx > safeMaxH + 0.5) {
        // Pull the immediately preceding figure (and any keepNext headings directly above it) if page wasn't ONLY that figure
        let pullFrom = currentItems.length - 1;
        while (
          pullFrom > 0 &&
          blocks[currentItems[pullFrom - 1].blockIndex]?.keepNext
        ) {
          pullFrom--;
        }
        if (pullFrom > 0) {
          const pulled = currentItems.splice(pullFrom);
          commitPage();
          for (const item of pulled) {
            const pb = blocks[item.blockIndex];
            const g = collapsedGap(pb.marginTopPx);
            usedHeight += g + Math.max(0, pb.heightPx);
            prevMarginBottom = pb.marginBottomPx;
            currentItems.push(item);
          }
        } else {
          commitPage();
        }
      }
    }

    if (blk.kind === "table" && blk.tableRowHeightsPx && blk.tableRowHeightsPx.length > 0) {
      const rowHeights = blk.tableRowHeightsPx;
      const headerH = Math.max(0, blk.tableHeaderHeightPx ?? 0);
      const totalTableRowsH = rowHeights.reduce((a, b) => a + Math.max(0, b), 0);
      const gapBeforeTable = collapsedGap(blk.marginTopPx);
      const fullTableH = headerH + totalTableRowsH;

      if (usedHeight + gapBeforeTable + fullTableH <= safeMaxH + 0.5) {
        currentItems.push({
          blockIndex: i,
          rowRange: [0, rowHeights.length],
          includeTableHeader: headerH > 0,
        });
        usedHeight += gapBeforeTable + fullTableH;
        prevMarginBottom = blk.marginBottomPx;
        continue;
      }

      const minFirstTableH = headerH + Math.max(0, rowHeights[0]);
      if (currentItems.length > 0 && usedHeight + gapBeforeTable + minFirstTableH > safeMaxH + 0.5) {
        // If preceded by non-heading blocks plus keepNext headings, move the heading group together
        let pullFrom = currentItems.length;
        while (
          pullFrom > 0 &&
          blocks[currentItems[pullFrom - 1].blockIndex]?.keepNext
        ) {
          pullFrom--;
        }
        if (pullFrom > 0) {
          const pulledHeadings =
            pullFrom < currentItems.length ? currentItems.splice(pullFrom) : [];
          commitPage();
          for (const ph of pulledHeadings) {
            const pb = blocks[ph.blockIndex];
            const g = collapsedGap(pb.marginTopPx);
            usedHeight += g + Math.max(0, pb.heightPx);
            prevMarginBottom = pb.marginBottomPx;
            currentItems.push(ph);
          }
        }
      }

      let rowCursor = 0;
      while (rowCursor < rowHeights.length) {
        const startGap = currentItems.length === 0 ? 0 : collapsedGap(blk.marginTopPx);
        const availH = safeMaxH - usedHeight - startGap;
        if (currentItems.length > 0 && headerH + rowHeights[rowCursor] > availH + 0.5) {
          commitPage();
          continue;
        }
        const sliceAvail = currentItems.length === 0 ? safeMaxH : availH;
        let accumulated = headerH;
        let endCursor = rowCursor;
        while (endCursor < rowHeights.length) {
          const rh = Math.max(0, rowHeights[endCursor]);
          if (endCursor > rowCursor && accumulated + rh > sliceAvail + 0.5) {
            break;
          }
          accumulated += rh;
          endCursor++;
        }
        currentItems.push({
          blockIndex: i,
          rowRange: [rowCursor, endCursor],
          includeTableHeader: headerH > 0,
        });
        usedHeight += startGap + accumulated;
        prevMarginBottom = endCursor === rowHeights.length ? blk.marginBottomPx : 0;
        rowCursor = endCursor;
        if (rowCursor < rowHeights.length) {
          commitPage();
        }
      }
      continue;
    }

    const gap = collapsedGap(blk.marginTopPx);
    const blockH = Math.max(0, blk.heightPx);
    if (currentItems.length > 0 && usedHeight + gap + blockH > safeMaxH + 0.5) {
      commitPage();
    }

    const placeGap = collapsedGap(blk.marginTopPx);
    currentItems.push({ blockIndex: i });
    usedHeight += placeGap + blockH;
    prevMarginBottom = blk.marginBottomPx;
  }

  commitPage();
  return pages;
}
