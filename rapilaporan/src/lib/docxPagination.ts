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
  titlePg: boolean;
  pgNumFmt: string | null;
  pgNumStart: number | null;
  footerDistanceMm: number;
  headerDistanceMm: number;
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
const TRAILING_PAGE_TOKEN_RE = /\s+(?:\d+|[ivxlcdm]+)\s*$/i;
const DOT_LEADER_PAGE_RE = /\.{3,}\s*(?:\d+|[ivxlcdm]+)\s*$/i;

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

    const pgMar = findDirectChild(sectPr, "pgMar");
    const footerTwips = Number(getWAttr(pgMar, "footer") ?? 720);
    const headerTwips = Number(getWAttr(pgMar, "header") ?? 720);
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
            !hasTocFormatting &&
            !isTocHeading &&
            BODY_CHAPTER_ONE_HEADING_RE.test(textNorm);

          paragraphAnchors.push({
            textNorm,
            sectionIndex: currSect,
            isTocEntry: hasTocFormatting,
            isChapterOneHeading,
            kind: "p",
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
        if (tblText) {
          paragraphAnchors.push({
            textNorm: tblText,
            sectionIndex: currSect,
            isTocEntry: inTocZone,
            kind: "tbl",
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
      const placement =
        fallbackRule.pageNumbering.mode === "international" ? "header" : "footer";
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
        placement =
          fallbackRule.pageNumbering.mode === "international" ? "header" : "footer";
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
