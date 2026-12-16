import JSZip from "jszip";
import type {
  FormatRule,
  PaperSize,
  TemplateAnalysisResult,
  TemplateCorrectionItem,
} from "@/types/format";
import { classifyDocumentBlocks, TEMPLATE_NOTE_RE, TEMPLATE_PLACEHOLDER_RE } from "./docxClassifier";
import { auditDocx, getBodyChildren, getEffectiveRunProps } from "./docxEngine";
import { isSignatureOrApprovalTable } from "./docx/sharedHelpers";
import { extractDocxPaginationPlan } from "./docxPagination";
import { isIndonesianText } from "./foreignDetector";
import {
  W_NS,
  computeLineSpacingFromElement,
  findDirectChild,
  findDirectChildren,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasExplicitPageBreak,
  hasLeadingIndentTab,
  isParagraphBold,
  parseBulletNumKeys,
  parseStylesContext,
  resolveStyleProp,
  twipToCm,
  type ResolvedStyleContext,
} from "./ooxml";

interface SectionSpec {
  index: number;
  paper: PaperSize;
  customPaperTwip?: { w: number; h: number; label?: string };
  paperLabel: string;
  isLandscape: boolean;
  marginsCm: { top: number; bottom: number; left: number; right: number };
  headerFooterCm?: { header?: number; footer?: number };
  columns: 1 | 2;
  columnGapCm: number;
  charWeight: number;
  hasBabHeading: boolean;
}

const DECORATIVE_FONTS = new Set([
  "symbol",
  "wingdings",
  "wingdings 2",
  "wingdings 3",
  "webdings",
  "segoe ui symbol",
  "segoe ui emoji",
  "cambria math",
  "mt extra",
  "marlett",
]);

const SYMBOL_ONLY_TEXT_RE =
  /^[\s\u2022\u25CF\u25CB\u25A0\u25A1\u2713\u2714\u2717\u2718\uF000-\uFFFF\-–—*•]+$/;

function roundCmFromTwip(twip: number): number {
  const cm = twipToCm(twip);
  const nearHalf = Math.round(cm * 2) / 2;
  if (Math.abs(cm - nearHalf) <= 0.03) {
    return Number(nearHalf.toFixed(2));
  }
  return Math.round(cm * 100) / 100;
}

function roundHalfPt(pt: number): number {
  return Math.round(pt * 2) / 2;
}

function snapLineSpacing(val: number): number {
  const standards = [1.0, 1.15, 1.5, 2.0];
  for (const s of standards) {
    if (Math.abs(val - s) <= 0.05) return s;
  }
  return Math.round(val * 100) / 100;
}

function weightedMode<T extends string | number>(
  entries: Array<{ value: T; weight: number }>
): {
  value: T | undefined;
  totalWeight: number;
  topShare: number;
  distinctValues: Array<{ value: T; weight: number }>;
} {
  if (entries.length === 0) {
    return { value: undefined, totalWeight: 0, topShare: 0, distinctValues: [] };
  }
  const totals = new Map<T, number>();
  let totalWeight = 0;
  for (const entry of entries) {
    if (entry.weight <= 0) continue;
    totals.set(entry.value, (totals.get(entry.value) ?? 0) + entry.weight);
    totalWeight += entry.weight;
  }
  const sorted = [...totals.entries()]
    .map(([value, weight]) => ({ value, weight }))
    .sort((a, b) => b.weight - a.weight);
  if (sorted.length === 0 || totalWeight === 0) {
    return { value: undefined, totalWeight: 0, topShare: 0, distinctValues: [] };
  }
  return {
    value: sorted[0].value,
    totalWeight,
    topShare: sorted[0].weight / totalWeight,
    distinctValues: sorted,
  };
}

function isDecorativeFontRun(font: string, runText: string): boolean {
  if (DECORATIVE_FONTS.has(font.trim().toLowerCase())) return true;
  if (runText.length > 0 && SYMBOL_ONLY_TEXT_RE.test(runText)) return true;
  return false;
}

function classifyPaperTwips(
  wTwip: number,
  hTwip: number
): {
  paper: PaperSize;
  customPaperTwip?: { w: number; h: number; label?: string };
  label: string;
} {
  const shortSide = Math.min(wTwip, hTwip);
  const longSide = Math.max(wTwip, hTwip);
  if (Math.abs(shortSide - 11906) <= 180 && Math.abs(longSide - 16838) <= 220) {
    return { paper: "A4", label: "A4" };
  }
  if (Math.abs(shortSide - 12240) <= 180 && Math.abs(longSide - 15840) <= 220) {
    return { paper: "Letter", label: "Letter" };
  }
  const wCm = (wTwip / 567).toFixed(1);
  const hCm = (hTwip / 567).toFixed(1);
  let tag = `${wCm}×${hCm} cm`;
  if (Math.abs(shortSide - 12240) <= 250 && Math.abs(longSide - 18711) <= 350) {
    tag = `F4/Folio (${wCm}×${hCm} cm)`;
  } else if (Math.abs(shortSide - 12240) <= 200 && Math.abs(longSide - 20160) <= 250) {
    tag = `Legal (${wCm}×${hCm} cm)`;
  }
  return {
    paper: "A4",
    customPaperTwip: { w: wTwip, h: hTwip, label: tag },
    label: tag,
  };
}

function parseSectPrProps(
  sectPr: Element,
  index: number,
  charWeight: number,
  hasBabHeading: boolean
): SectionSpec {
  const pgSz = findDirectChild(sectPr, "pgSz");
  const wRaw = Number(getWAttr(pgSz, "w") ?? 0);
  const hRaw = Number(getWAttr(pgSz, "h") ?? 0);
  const isLandscape = getWAttr(pgSz, "orient") === "landscape" || (wRaw > hRaw * 1.15 && hRaw > 2000);
  const paperInfo =
    wRaw > 2000 && hRaw > 2000
      ? classifyPaperTwips(wRaw, hRaw)
      : { paper: "A4" as PaperSize, label: "A4" };

  const pgMar = findDirectChild(sectPr, "pgMar");
  const top = roundCmFromTwip(Number(getWAttr(pgMar, "top") ?? 1440));
  const bottom = roundCmFromTwip(Number(getWAttr(pgMar, "bottom") ?? 1440));
  const left = roundCmFromTwip(Number(getWAttr(pgMar, "left") ?? 1440));
  const right = roundCmFromTwip(Number(getWAttr(pgMar, "right") ?? 1440));
  const headerRaw = getWAttr(pgMar, "header");
  const footerRaw = getWAttr(pgMar, "footer");
  const headerCm =
    headerRaw !== null && Number.isFinite(Number(headerRaw))
      ? roundCmFromTwip(Number(headerRaw))
      : undefined;
  const footerCm =
    footerRaw !== null && Number.isFinite(Number(footerRaw))
      ? roundCmFromTwip(Number(footerRaw))
      : undefined;
  const headerFooterCm =
    headerCm !== undefined || footerCm !== undefined
      ? {
          ...(headerCm !== undefined ? { header: headerCm } : {}),
          ...(footerCm !== undefined ? { footer: footerCm } : {}),
        }
      : undefined;

  const cols = findDirectChild(sectPr, "cols");
  const colCountRaw = Number(getWAttr(cols, "num") ?? 1);
  const columns: 1 | 2 = colCountRaw === 2 ? 2 : 1;
  const colSpaceRaw = Number(getWAttr(cols, "space") ?? 0);
  const columnGapCm = columns === 2 ? (colSpaceRaw > 0 ? roundCmFromTwip(colSpaceRaw) : 0.64) : 0.64;

  return {
    index,
    paper: paperInfo.paper,
    customPaperTwip: paperInfo.customPaperTwip,
    paperLabel: paperInfo.label,
    isLandscape,
    marginsCm: { top, bottom, left, right },
    ...(headerFooterCm ? { headerFooterCm } : {}),
    columns,
    columnGapCm,
    charWeight,
    hasBabHeading,
  };
}

function getParagraphPStyleVal(p: Element): string {
  const pPr = findDirectChild(p, "pPr");
  const pStyle = pPr ? findDirectChild(pPr, "pStyle") : null;
  return getWAttr(pStyle, "val") ?? "";
}

function getEffectiveParagraphProps(
  p: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext
): {
  jc: string;
  jcExplicit: boolean;
  lineSpacing: number;
  spaceBeforePt: number;
  spaceAfterPt: number;
  firstLineCm: number;
  leftIndTwip: number;
  hasTabIndent: boolean;
  pageBreakBefore: boolean;
  pPrRPr: Element | null;
} {
  const pPr = findDirectChild(p, "pPr");
  const jcEl = pPr ? findDirectChild(pPr, "jc") : null;
  const rawJc = getWAttr(jcEl, "val") ?? resolveStyleProp(styleCtx, pStyleVal, "jc");
  const jcExplicit = Boolean(rawJc);
  const jc = rawJc ?? "left";

  const spacing = pPr ? findDirectChild(pPr, "spacing") : null;
  const effSizePt =
    resolveStyleProp(styleCtx, pStyleVal, "sizePt") ?? styleCtx.defaultSizePt ?? 12;
  const computedLine = computeLineSpacingFromElement(spacing, effSizePt);
  const lineSpacing =
    computedLine !== undefined
      ? snapLineSpacing(computedLine)
      : (resolveStyleProp(styleCtx, pStyleVal, "lineSpacing") ?? styleCtx.defaultLineSpacing);

  const beforeRaw = getWAttr(spacing, "before");
  const beforeAuto = getWAttr(spacing, "beforeAutospacing");
  let spaceBeforePt = resolveStyleProp(styleCtx, pStyleVal, "spaceBeforePt") ?? 0;
  if (beforeRaw !== null && Number.isFinite(Number(beforeRaw))) {
    spaceBeforePt = Math.round((Number(beforeRaw) / 20) * 10) / 10;
  } else if (beforeAuto === "1" || beforeAuto === "true") {
    spaceBeforePt = 8;
  }

  const afterRaw = getWAttr(spacing, "after");
  const afterAuto = getWAttr(spacing, "afterAutospacing");
  let spaceAfterPt =
    resolveStyleProp(styleCtx, pStyleVal, "spaceAfterPt") ?? styleCtx.defaultSpaceAfterPt;
  if (afterRaw !== null && Number.isFinite(Number(afterRaw))) {
    spaceAfterPt = Math.round((Number(afterRaw) / 20) * 10) / 10;
  } else if (afterAuto === "1" || afterAuto === "true") {
    spaceAfterPt = 8;
  }

  const ind = pPr ? findDirectChild(pPr, "ind") : null;
  const firstLineAttr = getWAttr(ind, "firstLine") ?? getWAttr(ind, "firstLineChars");
  const hangingAttr = getWAttr(ind, "hanging");
  const hasTabIndent = hasLeadingIndentTab(p);
  let firstLineCm = 0;
  if (firstLineAttr !== null && Number.isFinite(Number(firstLineAttr)) && Number(firstLineAttr) >= 0) {
    if (getWAttr(ind, "firstLine") !== null) {
      firstLineCm = roundCmFromTwip(Number(firstLineAttr));
    } else {
      firstLineCm = roundCmFromTwip((Number(firstLineAttr) / 100) * 240);
    }
  } else if (hangingAttr !== null && Number(hangingAttr) > 0) {
    firstLineCm = 0;
  } else {
    firstLineCm = resolveStyleProp(styleCtx, pStyleVal, "firstLineCm") ?? 0;
  }

  const leftAttr = getWAttr(ind, "left") ?? getWAttr(ind, "start");
  const leftIndTwip =
    leftAttr !== null && Number.isFinite(Number(leftAttr))
      ? Number(leftAttr)
      : (resolveStyleProp(styleCtx, pStyleVal, "leftIndTwip") ?? 0);

  const pbEl = pPr ? findDirectChild(pPr, "pageBreakBefore") : null;
  const pbVal = getWAttr(pbEl, "val");
  const pageBreakBefore = pbEl !== null && pbVal !== "0" && pbVal !== "false";

  const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;

  return {
    jc,
    jcExplicit,
    lineSpacing,
    spaceBeforePt,
    spaceAfterPt,
    firstLineCm,
    leftIndTwip,
    hasTabIndent,
    pageBreakBefore,
    pPrRPr,
  };
}

function detectChapterNumbering(
  stylesDoc: Document | null,
  numberingDoc: Document | null,
  h1Blocks: Array<{ text: string }>
): "arabic" | "roman" | undefined {
  let numArabicVotes = 0;
  let numRomanVotes = 0;

  if (numberingDoc) {
    const abstractByNumId = new Map<string, string>();
    for (const numEl of Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "num"))) {
      const nId = getWAttr(numEl, "numId");
      const absRef = findDirectChild(numEl, "abstractNumId");
      const aId = getWAttr(absRef, "val");
      if (nId && aId) abstractByNumId.set(nId, aId);
    }

    const lvlsByAbstract = new Map<
      string,
      Array<{ ilvl: string; numFmt: string; lvlText: string }>
    >();
    for (const absEl of Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "abstractNum"))) {
      const aId = getWAttr(absEl, "abstractNumId");
      if (!aId) continue;
      const lvls: Array<{ ilvl: string; numFmt: string; lvlText: string }> = [];
      for (const lvlEl of findDirectChildren(absEl, "lvl")) {
        const ilvl = getWAttr(lvlEl, "ilvl") ?? "0";
        const numFmt = getWAttr(findDirectChild(lvlEl, "numFmt"), "val") ?? "";
        const lvlText = getWAttr(findDirectChild(lvlEl, "lvlText"), "val") ?? "";
        lvls.push({ ilvl, numFmt, lvlText });
      }
      lvlsByAbstract.set(aId, lvls);
    }

    let h1NumId: string | null = null;
    let h1Ilvl = "0";
    if (stylesDoc) {
      for (const st of Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style"))) {
        if ((getWAttr(st, "styleId") ?? "").toLowerCase() === "heading1") {
          const pPr = findDirectChild(st, "pPr");
          const numPr = pPr ? findDirectChild(pPr, "numPr") : null;
          if (numPr) {
            h1NumId = getWAttr(findDirectChild(numPr, "numId"), "val");
            h1Ilvl = getWAttr(findDirectChild(numPr, "ilvl"), "val") ?? "0";
          }
          break;
        }
      }
    }

    if (h1NumId && h1NumId !== "0") {
      const aId = abstractByNumId.get(h1NumId);
      const lvl = aId ? lvlsByAbstract.get(aId)?.find((l) => l.ilvl === h1Ilvl) : undefined;
      if (lvl && /\b(?:BAB|CHAPTER|BAGIAN)\b/i.test(lvl.lvlText)) {
        if (lvl.numFmt === "decimal") numArabicVotes += 3;
        else if (lvl.numFmt === "upperRoman" || lvl.numFmt === "lowerRoman") numRomanVotes += 3;
      }
    }

    if (numArabicVotes === 0 && numRomanVotes === 0) {
      for (const lvls of lvlsByAbstract.values()) {
        for (const lvl of lvls) {
          if (/\b(?:BAB|CHAPTER|BAGIAN)\s+%\d/i.test(lvl.lvlText)) {
            if (lvl.numFmt === "decimal") numArabicVotes++;
            else if (lvl.numFmt === "upperRoman" || lvl.numFmt === "lowerRoman") numRomanVotes++;
          }
        }
      }
    }
  }

  for (const blk of h1Blocks) {
    const t = blk.text.trim();
    if (/^(?:BAB|CHAPTER|BAGIAN)\s+\d+\b/i.test(t)) {
      numArabicVotes += 2;
    } else if (/^(?:BAB|CHAPTER|BAGIAN)\s+[IVXLCDM]+\b/i.test(t)) {
      numRomanVotes += 2;
    }
  }

  if (numArabicVotes > numRomanVotes) return "arabic";
  if (numRomanVotes > numArabicVotes) return "roman";
  return undefined;
}

function detectSubheadingHangingCm(
  stylesDoc: Document | null,
  numberingDoc: Document | null,
  h2Blocks: Array<{ el: Element; pStyleVal: string; text: string }>,
  h3Blocks: Array<{ el: Element; pStyleVal: string; text: string }>
): { h2HangingCm?: number; h3HangingCm?: number } {

  const extractStyleInd = (
    doc: Document | null,
    styleId: string
  ): { numId?: string; ilvl?: string; hangingTwip?: number } => {
    if (!doc) return {};
    for (const st of Array.from(doc.getElementsByTagNameNS(W_NS, "style"))) {
      if ((getWAttr(st, "styleId") ?? "").toLowerCase() === styleId.toLowerCase()) {
        const pPr = findDirectChild(st, "pPr");
        const numPr = pPr ? findDirectChild(pPr, "numPr") : null;
        const ind = pPr ? findDirectChild(pPr, "ind") : null;
        const hRaw = ind ? Number(getWAttr(ind, "hanging") ?? NaN) : NaN;
        return {
          numId: numPr ? getWAttr(findDirectChild(numPr, "numId"), "val") ?? undefined : undefined,
          ilvl: numPr ? getWAttr(findDirectChild(numPr, "ilvl"), "val") ?? "0" : undefined,
          hangingTwip: Number.isFinite(hRaw) && hRaw >= 120 ? hRaw : undefined,
        };
      }
    }
    return {};
  };

  const numHangingByStyle = new Map<string, number>();
  const numHangingByKey = new Map<string, number>();
  if (numberingDoc) {
    const abstractByNumId = new Map<string, string>();
    for (const numEl of Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "num"))) {
      const nId = getWAttr(numEl, "numId");
      const aId = getWAttr(findDirectChild(numEl, "abstractNumId"), "val");
      if (nId && aId) abstractByNumId.set(nId, aId);
    }
    const lvlHangingByAbstract = new Map<string, Array<{ ilvl: string; pStyle: string; hangingTwip: number }>>();
    for (const absEl of Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "abstractNum"))) {
      const aId = getWAttr(absEl, "abstractNumId");
      if (!aId) continue;
      const list: Array<{ ilvl: string; pStyle: string; hangingTwip: number }> = [];
      for (const lvlEl of findDirectChildren(absEl, "lvl")) {
        const ilvl = getWAttr(lvlEl, "ilvl") ?? "0";
        const pStyle = (getWAttr(findDirectChild(lvlEl, "pStyle"), "val") ?? "").toLowerCase();
        const pPr = findDirectChild(lvlEl, "pPr");
        const ind = pPr ? findDirectChild(pPr, "ind") : null;
        const hRaw = ind ? Number(getWAttr(ind, "hanging") ?? NaN) : NaN;
        if (Number.isFinite(hRaw) && hRaw >= 120) {
          list.push({ ilvl, pStyle, hangingTwip: hRaw });
          if (pStyle) numHangingByStyle.set(pStyle, hRaw);
        }
      }
      lvlHangingByAbstract.set(aId, list);
    }
    for (const [nId, aId] of abstractByNumId.entries()) {
      for (const lvl of lvlHangingByAbstract.get(aId) ?? []) {
        numHangingByKey.set(`${nId}:${lvl.ilvl}`, lvl.hangingTwip);
      }
    }
  }

  const resolveLevel = (
    styleId: string,
    hBlocks: Array<{ el: Element; pStyleVal: string; text: string }>
  ): number | undefined => {
    const styleKey = styleId.toLowerCase();
    const stInfo = extractStyleInd(stylesDoc, styleId);
    if (stInfo.numId && stInfo.numId !== "0") {
      const linked = numHangingByKey.get(`${stInfo.numId}:${stInfo.ilvl ?? "0"}`);
      if (linked) return twipToCm(linked);
    }
    const byLvlStyle = numHangingByStyle.get(styleKey);
    if (byLvlStyle) return twipToCm(byLvlStyle);
    if (stInfo.hangingTwip) return twipToCm(stInfo.hangingTwip);

    const votes: Array<{ value: number; weight: number }> = [];
    for (const blk of hBlocks) {
      const pPr = findDirectChild(blk.el, "pPr");
      const ind = pPr ? findDirectChild(pPr, "ind") : null;
      const hRaw = ind ? Number(getWAttr(ind, "hanging") ?? NaN) : NaN;
      if (Number.isFinite(hRaw) && hRaw >= 120) {
        votes.push({ value: twipToCm(hRaw), weight: Math.max(1, blk.text.length) });
      }
    }
    return weightedMode(votes).value;
  };

  return {
    h2HangingCm: resolveLevel("Heading2", h2Blocks),
    h3HangingCm: resolveLevel("Heading3", h3Blocks),
  };
}

function measureParagraphTextMetrics(
  p: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext,
  pPrRPr: Element | null,
  ignoreDecorative = true
): {
  dominantFont: string | undefined;
  dominantSizePt: number | undefined;
  dominantColor: string | undefined;
  hasCaps: boolean;
  fontsUsed: Set<string>;
  sizesUsed: Set<number>;
  hasThemeOverride: boolean;
} {
  const runs = getParagraphVisibleRuns(p);
  const fontVotes: Array<{ value: string; weight: number }> = [];
  const sizeVotes: Array<{ value: number; weight: number }> = [];
  const colorVotes: Array<{ value: string; weight: number }> = [];
  const fontsUsed = new Set<string>();
  const sizesUsed = new Set<number>();
  let hasThemeOverride = false;
  let hasCaps = resolveStyleProp(styleCtx, pStyleVal, "caps") === true;

  if (pPrRPr) {
    const pCaps = findDirectChild(pPrRPr, "caps");
    if (pCaps && getWAttr(pCaps, "val") !== "0" && getWAttr(pCaps, "val") !== "false") {
      hasCaps = true;
    }
  }

  for (const r of runs) {
    const rText = getRunText(r);
    const weight = Math.max(1, rText.trim().length);
    const props = getEffectiveRunProps(r, pStyleVal, styleCtx, pPrRPr);
    if (ignoreDecorative && isDecorativeFontRun(props.font, rText)) {
      continue;
    }
    const rPr = findDirectChild(r, "rPr");
    const rCaps = rPr ? findDirectChild(rPr, "caps") : null;
    if (rCaps && getWAttr(rCaps, "val") !== "0" && getWAttr(rCaps, "val") !== "false") {
      hasCaps = true;
    }
    const roundedSize = roundHalfPt(props.sizePt);
    fontVotes.push({ value: props.font, weight });
    sizeVotes.push({ value: roundedSize, weight });
    fontsUsed.add(props.font);
    sizesUsed.add(roundedSize);
    if (props.hasThemeMismatch) hasThemeOverride = true;
    const upperCol = props.color.toUpperCase();
    if (upperCol && upperCol !== "AUTO" && upperCol !== "000000") {
      colorVotes.push({ value: upperCol, weight });
    }
  }

  return {
    dominantFont: weightedMode(fontVotes).value,
    dominantSizePt: weightedMode(sizeVotes).value,
    dominantColor: weightedMode(colorVotes).value,
    hasCaps,
    fontsUsed,
    sizesUsed,
    hasThemeOverride,
  };
}

function computeSectionMetrics(
  bodyChildren: Element[]
): { weights: Map<Element, number>; hasBabMap: Map<Element, boolean> } {
  const weights = new Map<Element, number>();
  const hasBabMap = new Map<Element, boolean>();
  let currentChars = 0;
  let currentHasBab = false;
  for (const el of bodyChildren) {
    if (el.localName === "p") {
      const pPr = findDirectChild(el, "pPr");
      const sectPr = pPr ? findDirectChild(pPr, "sectPr") : null;
      const txt = getParagraphText(el).trim();
      currentChars += txt.length;
      if (
        /^(?:BAB\s+[IVXLCDM0-9]+\b|CHAPTER\s+[IVXLCDM0-9]+\b|PENDAHULUAN\b)/i.test(txt)
      ) {
        currentHasBab = true;
      }
      if (sectPr) {
        weights.set(sectPr, currentChars);
        hasBabMap.set(sectPr, currentHasBab);
        currentChars = 0;
        currentHasBab = false;
      }
    } else if (el.localName === "tbl") {
      const ps = el.getElementsByTagNameNS(W_NS, "p");
      for (let i = 0; i < ps.length; i++) {
        currentChars += getParagraphText(ps[i]).trim().length;
      }
    } else if (el.localName === "sectPr") {
      weights.set(el, currentChars);
      hasBabMap.set(el, currentHasBab);
      currentChars = 0;
      currentHasBab = false;
    }
  }
  return { weights, hasBabMap };
}

function normalizeCleanTemplateName(fileName: string): string {
  const base = fileName.replace(/\.docx$/i, "").replace(/[_-]+/g, " ").trim();
  if (!base) return "Template Kustom";
  return base.length > 36 ? `${base.slice(0, 33).trim()}...` : base;
}

function addCorrectionUnique(
  list: TemplateCorrectionItem[],
  seenFields: Set<string>,
  item: TemplateCorrectionItem
): void {
  if (seenFields.has(item.field)) return;
  seenFields.add(item.field);
  list.push(item);
}

/**
 * Extracts formatting specifications from a reference `.docx` template, optionally
 * normalizes inconsistencies in Auto-Correct mode, and audits it for reporting.
 */
export async function extractRuleFromTemplate(
  file: File,
  options?: { autoCorrectStructure?: boolean }
): Promise<TemplateAnalysisResult> {
  const autoCorrect = options?.autoCorrectStructure ?? false;
  const buf = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buf);

  const docEntry = zip.file("word/document.xml");
  if (!docEntry) {
    throw new Error("File template .docx tidak valid: word/document.xml tidak ditemukan.");
  }

  const parser = new DOMParser();
  const docXml = parser.parseFromString(await docEntry.async("string"), "application/xml");
  const stylesEntry = zip.file("word/styles.xml");
  const stylesDoc = stylesEntry
    ? parser.parseFromString(await stylesEntry.async("string"), "application/xml")
    : null;
  const numberingEntry = zip.file("word/numbering.xml");
  const numberingDoc = numberingEntry
    ? parser.parseFromString(await numberingEntry.async("string"), "application/xml")
    : null;
  const themeEntry = zip.file("word/theme/theme1.xml");
  const themeDoc = themeEntry
    ? parser.parseFromString(await themeEntry.async("string"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc, themeDoc);

  // Resolve Normal style inheritance from word/styles.xml BEFORE document sampling
  const baseNormalStyleId = styleCtx.defaultParagraphStyleId || "Normal";
  const normalFont = resolveStyleProp(styleCtx, baseNormalStyleId, "font") ?? styleCtx.defaultFont;
  const normalSizePt = resolveStyleProp(styleCtx, baseNormalStyleId, "sizePt") ?? styleCtx.defaultSizePt;
  const normalLineSpacing =
    resolveStyleProp(styleCtx, baseNormalStyleId, "lineSpacing") ?? styleCtx.defaultLineSpacing;
  const normalSpaceAfterPt =
    resolveStyleProp(styleCtx, baseNormalStyleId, "spaceAfterPt") ?? styleCtx.defaultSpaceAfterPt;
  const normalFirstLineCm =
    resolveStyleProp(styleCtx, baseNormalStyleId, "firstLineCm") ?? styleCtx.defaultFirstLineCm;
  const normalJc = resolveStyleProp(styleCtx, baseNormalStyleId, "jc") ?? styleCtx.defaultJc;

  const paginationPlan = await extractDocxPaginationPlan(buf);
  const detectedHeadersFooters =
    paginationPlan.hasAnyPageNumbering ||
    Object.keys(zip.files).some((name) => /^word\/(?:header|footer)\d*\.xml$/i.test(name));

  const body = docXml.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    throw new Error("Struktur word/document.xml tidak memiliki elemen <w:body>.");
  }

  const bulletNumKeys = parseBulletNumKeys(numberingDoc);
  const bodyChildren = getBodyChildren(body);
  const corrections: TemplateCorrectionItem[] = [];
  const seenFields = new Set<string>();

  // 1. Collect all sections & weight them by text length, preferring main-body portrait sections
  const { weights: sectionWeights, hasBabMap } = computeSectionMetrics(bodyChildren);
  const sectionDomList: Element[] = [];
  for (const el of bodyChildren) {
    if (el.localName === "p") {
      const pPr = findDirectChild(el, "pPr");
      const sectPr = pPr ? findDirectChild(pPr, "sectPr") : null;
      if (sectPr) sectionDomList.push(sectPr);
    } else if (el.localName === "sectPr") {
      sectionDomList.push(el);
    }
  }

  const sections: SectionSpec[] = sectionDomList.map((sectPr, idx) =>
    parseSectPrProps(
      sectPr,
      idx,
      Math.max(1, sectionWeights.get(sectPr) ?? 0),
      hasBabMap.get(sectPr) ?? false
    )
  );

  // Content portrait sections: exclude cover (#0 when later sections carry real content) & landscape sections
  const contentPortraitSections = sections.filter(
    (s, idx) =>
      !s.isLandscape &&
      !(sections.length > 1 && idx === 0 && !s.hasBabHeading && (sectionWeights.get(sectionDomList[0]) ?? 0) < 1200)
  );
  const nonCoverSections =
    sections.length > 1
      ? sections.filter((s, idx) => !(idx === 0 && !s.hasBabHeading && (sectionWeights.get(sectionDomList[0]) ?? 0) < 1200))
      : sections;
  const activeSections =
    contentPortraitSections.length > 0
      ? contentPortraitSections
      : nonCoverSections.length > 0
        ? nonCoverSections
        : sections;

  const paperMode = weightedMode(
    activeSections.map((s) => ({ value: s.paperLabel, weight: s.charWeight }))
  );
  const chosenPaperSpec =
    activeSections.find((s) => s.hasBabHeading) ??
    activeSections.find((s) => s.paperLabel === paperMode.value) ??
    activeSections[activeSections.length - 1] ??
    sections[0];
  const paper: PaperSize = chosenPaperSpec?.paper ?? "A4";
  const customPaperTwip = chosenPaperSpec?.customPaperTwip;

  if ((paperMode.distinctValues.length ?? 0) > 1) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Ukuran Kertas Antar-Section",
      issue: `Template mencampur ${paperMode.distinctValues.map((d) => d.value).join(" dan ")} antar-section.`,
      resolution: `Disatukan mengikuti section konten utama (${chosenPaperSpec.paperLabel}).`,
    });
  }

  const marginCandidateSections =
    contentPortraitSections.length > 0 ? contentPortraitSections : activeSections;
  const marginSignatureMode = weightedMode(
    marginCandidateSections.map((s) => ({
      value: `${s.marginsCm.top}-${s.marginsCm.left}-${s.marginsCm.bottom}-${s.marginsCm.right}`,
      weight: s.charWeight,
    }))
  );
  const babBodySection = marginCandidateSections.find((s) => s.hasBabHeading);
  const lastPortraitBodySection =
    marginCandidateSections.length > 0
      ? marginCandidateSections[marginCandidateSections.length - 1]
      : undefined;
  const chosenMarginSection =
    babBodySection ??
    marginCandidateSections.find(
      (s) =>
        `${s.marginsCm.top}-${s.marginsCm.left}-${s.marginsCm.bottom}-${s.marginsCm.right}` ===
        marginSignatureMode.value
    ) ??
    lastPortraitBodySection ??
    activeSections[0];

  const marginsCm = {
    top: chosenMarginSection?.marginsCm.top ?? 3,
    bottom: chosenMarginSection?.marginsCm.bottom ?? 3,
    left: chosenMarginSection?.marginsCm.left ?? 4,
    right: chosenMarginSection?.marginsCm.right ?? 3,
  };
  const headerFooterCm = chosenMarginSection?.headerFooterCm;

  if ((marginSignatureMode.distinctValues.length ?? 0) > 1) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Margin Antar-Section",
      issue: `Ditemukan ${marginSignatureMode.distinctValues.length} kombinasi margin berbeda pada section portrait template.`,
      resolution: `Menggunakan margin konten utama (Atas ${marginsCm.top}, Kiri ${marginsCm.left}, Bawah ${marginsCm.bottom}, Kanan ${marginsCm.right} cm).`,
    });
  }

  if (autoCorrect) {
    for (const key of ["top", "bottom", "left", "right"] as const) {
      if (marginsCm[key] < 1.0 || marginsCm[key] > 6.5) {
        const orig = marginsCm[key];
        marginsCm[key] = Math.min(6.0, Math.max(1.5, orig));
        addCorrectionUnique(corrections, seenFields, {
          field: `Margin Ekstrem (${key})`,
          issue: `Margin ${key} template tercatat tidak wajar (${orig} cm).`,
          resolution: `Dinormalisasi ke ${marginsCm[key]} cm agar tetap aman dicetak.`,
        });
      }
    }
  }

  const colMode = weightedMode(
    activeSections.map((s) => ({ value: s.columns, weight: s.charWeight }))
  );
  const columns: 1 | 2 = colMode.value === 2 ? 2 : 1;
  const colGapMode = weightedMode(
    activeSections
      .filter((s) => s.columns === columns)
      .map((s) => ({ value: s.columnGapCm, weight: s.charWeight }))
  );
  const columnGapCm = columns === 2 ? (colGapMode.value ?? 0.64) : undefined;

  // 2. Initial classification pass using resolved styles.xml probe rule
  const styleH1Pt = resolveStyleProp(styleCtx, "Heading1", "sizePt") ?? normalSizePt;
  const styleH2Pt = resolveStyleProp(styleCtx, "Heading2", "sizePt") ?? normalSizePt;
  const styleH3Pt = resolveStyleProp(styleCtx, "Heading3", "sizePt") ?? normalSizePt;
  const styleH4Pt = resolveStyleProp(styleCtx, "Heading4", "sizePt") ?? styleH3Pt;

  const probeRule: FormatRule = {
    id: "probe-template",
    name: "Probe",
    description: "Probe",
    paper,
    customPaperTwip,
    columns,
    columnGapCm,
    marginsCm,
    fontFamily: normalFont || "Times New Roman",
    fontSizePt: normalSizePt || 12,
    lineSpacing: normalLineSpacing || 1.5,
    spaceAfterPt: normalSpaceAfterPt ?? 0,
    justifyBody: normalJc ? normalJc === "both" || normalJc === "distribute" : true,
    firstLineIndentCm: normalFirstLineCm ?? 0,
    abstractNoIndent: true,
    headings: {
      h1Pt: styleH1Pt,
      h2Pt: styleH2Pt,
      h3Pt: styleH3Pt,
      h4Pt: styleH4Pt,
      h1Center: resolveStyleProp(styleCtx, "Heading1", "jc") === "center",
    },
  };

  const blocks = classifyDocumentBlocks(
    bodyChildren,
    probeRule,
    styleCtx,
    bulletNumKeys,
    numberingDoc
  );

  const hasCoverPage = blocks.some((b) => b.role === "cover");
  const hasTableOfContents = blocks.some((b) => b.role === "toc");
  const hasBibliography = blocks.some((b) => b.role === "bibliography");

  // 3. Extract narrative body typography & paragraph geometry
  const bodyFontVotes: Array<{ value: string; weight: number }> = [];
  const bodySizeVotes: Array<{ value: number; weight: number }> = [];
  const bodySpacingVotes: Array<{ value: number; weight: number }> = [];
  const bodyAfterVotes: Array<{ value: number; weight: number }> = [];
  const justifyVotes: Array<{ value: string; weight: number }> = [];
  const explicitJustifyVotes: Array<{ value: string; weight: number }> = [];
  let explicitBothParaCount = 0;
  const indentPositiveVotes: Array<{ value: number; weight: number }> = [];
  let longBodyCount = 0;
  let longIndentedCount = 0;
  let longUnindentedCount = 0;
  let manualTabBodyCount = 0;
  let hasThemeFontNoise = false;

  const subheadingBodyLefts: Array<{ value: number; weight: number }> = [];
  const firstAfterHeadingIndents: boolean[] = [];
  const subsequentBodyIndents: boolean[] = [];
  const firstAfterHeadingIndentValues: number[] = [];
  const subsequentBodyIndentValues: number[] = [];
  const continuationIndentPositiveVotes: Array<{ value: number; weight: number }> = [];
  const META_INSTRUCTION_H1_RE =
    /^(?:KETENTUAN\s+PENULISAN|CATATAN\s+PENTING|PETUNJUK\s+(?:PENGISIAN|PENULISAN|PENGGUNAAN(?:\s+TEMPLATE)?)|ATURAN\s+PENULISAN)\b/i;
  const contentBlocks: typeof blocks = [];
  let skippingMetaZone = false;
  for (const blk of blocks) {
    if (blk.role === "h1") {
      if (META_INSTRUCTION_H1_RE.test(blk.text)) {
        skippingMetaZone = true;
        continue;
      }
      skippingMetaZone = false;
    } else if (skippingMetaZone) {
      continue;
    } else if (
      (blk.role === "h2" || blk.role === "toc-heading") &&
      META_INSTRUCTION_H1_RE.test(blk.text)
    ) {
      skippingMetaZone = true;
      continue;
    }
    contentBlocks.push(blk);
  }

  let currentHeadingDepth = 0;
  let prevWasHeading = false;
  const FRONT_MATTER_BOILERPLATE_HEADING_RE =
    /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN|MOTTO|PERSEMBAHAN|JUDUL)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN.*)?|KATA\s+PENGANTAR|PRAKATA|UCAPAN\s+TERIMA\s+KASIH|MOTTO(?:\s+(?:DAN|&)\s+PERSEMBAHAN)?|PERSEMBAHAN|ABSTRAK|ABSTRACT|RINGKASAN)\b/i;
  const MAIN_CHAPTER_HEADING_RE =
    /^(?:BAB\s+[IVXLCDM0-9]+\b|CHAPTER\s+[IVXLCDM0-9]+\b|BAGIAN\s+[IVXLCDM0-9]+\b|PENDAHULUAN\b|INTRODUCTION\b)/i;
  const BACK_MATTER_HEADING_RE =
    /^(?:DAFTAR\s+PUSTAKA|REFERENSI|REFERENCES|BIBLIOGRAPHY|WORKS\s+CITED|LAMPIRAN)\b/i;
  const NON_BODY_STYLE_RE =
    /^(?:No\s*Spacing|Title|Subtitle|Header|Footer|BalloonText|TOC\d*|Caption|FootnoteText|EndnoteText|MacroText|Code)$/i;

  const hasMainChapterHeading = contentBlocks.some(
    (b) => b.role === "h1" && MAIN_CHAPTER_HEADING_RE.test(b.text.trim())
  );
  let enteredMainChapters = !hasMainChapterHeading;
  let inFrontMatterBoilerplate = false;
  let inBackMatter = false;

  for (const blk of contentBlocks) {
    if (blk.role === "h1") {
      const hTxt = blk.text.trim();
      if (MAIN_CHAPTER_HEADING_RE.test(hTxt)) {
        enteredMainChapters = true;
        inFrontMatterBoilerplate = false;
        inBackMatter = false;
      } else if (BACK_MATTER_HEADING_RE.test(hTxt)) {
        inBackMatter = true;
      } else if (FRONT_MATTER_BOILERPLATE_HEADING_RE.test(hTxt)) {
        inFrontMatterBoilerplate = true;
      } else {
        inFrontMatterBoilerplate = false;
      }
      currentHeadingDepth = 1;
      prevWasHeading = true;
    } else if (blk.role === "h2") {
      currentHeadingDepth = 2;
      prevWasHeading = true;
    } else if (blk.role === "h3" || blk.role === "h4") {
      currentHeadingDepth = 3;
      prevWasHeading = true;
    } else if (blk.role !== "empty" && blk.role !== "protected-empty" && blk.role !== "hidden-anchor" && blk.role !== "body") {
      prevWasHeading = false;
    }

    if (blk.role !== "body") continue;
    if (!enteredMainChapters || inFrontMatterBoilerplate || inBackMatter) {
      prevWasHeading = false;
      continue;
    }
    if (NON_BODY_STYLE_RE.test(blk.pStyleVal.trim())) {
      prevWasHeading = false;
      continue;
    }
    if (blk.text.length < 25 || TEMPLATE_NOTE_RE.test(blk.text) || TEMPLATE_PLACEHOLDER_RE.test(blk.text)) {
      prevWasHeading = false;
      continue;
    }

    const pProps = getEffectiveParagraphProps(blk.el, blk.pStyleVal, styleCtx);
    const metrics = measureParagraphTextMetrics(
      blk.el,
      blk.pStyleVal,
      styleCtx,
      pProps.pPrRPr,
      true
    );

    const w = blk.text.length;
    if (metrics.dominantFont) bodyFontVotes.push({ value: metrics.dominantFont, weight: w });
    if (metrics.dominantSizePt) bodySizeVotes.push({ value: metrics.dominantSizePt, weight: w });
    if (metrics.hasThemeOverride) hasThemeFontNoise = true;
    bodySpacingVotes.push({ value: pProps.lineSpacing, weight: w });
    bodyAfterVotes.push({ value: pProps.spaceAfterPt, weight: w });

    if (currentHeadingDepth >= 3 && blk.text.length >= 40) {
      subheadingBodyLefts.push({ value: pProps.leftIndTwip > 240 ? 1 : 0, weight: w });
    }

    if (blk.text.length >= 60) {
      const isFirstAfterH = prevWasHeading;
      prevWasHeading = false;
      longBodyCount++;
      const normalizedJc = pProps.jc === "both" || pProps.jc === "distribute" ? "both" : pProps.jc;
      if (normalizedJc !== "center" && normalizedJc !== "right") {
        justifyVotes.push({ value: normalizedJc, weight: w });
        if (pProps.jcExplicit) {
          explicitJustifyVotes.push({ value: normalizedJc, weight: w });
          if (normalizedJc === "both") explicitBothParaCount++;
        }
      }
      if (pProps.hasTabIndent) {
        manualTabBodyCount++;
      }
      const effectiveFirstLine =
        pProps.firstLineCm > 0.05
          ? pProps.firstLineCm
          : pProps.hasTabIndent
            ? 1.27
            : 0;
      const isIndented = effectiveFirstLine >= 0.25;
      if (isFirstAfterH) {
        firstAfterHeadingIndents.push(isIndented);
        firstAfterHeadingIndentValues.push(effectiveFirstLine);
      } else {
        subsequentBodyIndents.push(isIndented);
        subsequentBodyIndentValues.push(effectiveFirstLine);
      }
      if (isIndented) {
        longIndentedCount++;
        // Prefer left==0 paragraphs so hanging/nested shifts don't distort body indent
        const indentWeight = pProps.leftIndTwip <= 60 ? w * 2 : w;
        indentPositiveVotes.push({ value: effectiveFirstLine, weight: indentWeight });
        if (!isFirstAfterH) {
          continuationIndentPositiveVotes.push({
            value: effectiveFirstLine,
            weight: indentWeight,
          });
        }
      } else {
        longUnindentedCount++;
      }
    } else {
      prevWasHeading = false;
    }
  }

  const fontMode = weightedMode(bodyFontVotes);
  const sizeMode = weightedMode(bodySizeVotes);
  const spacingMode = weightedMode(bodySpacingVotes);
  const afterMode = weightedMode(bodyAfterVotes);

  const fontFamily = fontMode.value ?? (normalFont || "Times New Roman");
  const defaultFontSize = normalSizePt || 12;
  const fontSizePt =
    sizeMode.value ??
    (autoCorrect ? roundHalfPt(defaultFontSize) : defaultFontSize);
  const defaultLineSpacing = normalLineSpacing || 1.5;
  const lineSpacing =
    spacingMode.value ??
    (autoCorrect ? snapLineSpacing(defaultLineSpacing) : defaultLineSpacing);
  const defaultSpaceAfter = normalSpaceAfterPt ?? 0;
  const spaceAfterPt =
    afterMode.value !== undefined
      ? afterMode.value
      : autoCorrect
        ? Math.round(defaultSpaceAfter * 10) / 10
        : defaultSpaceAfter;

  if ((fontMode.distinctValues.length ?? 0) > 1 && fontMode.topShare < 0.94) {
    const minorFonts = fontMode.distinctValues
      .slice(1, 4)
      .map((d) => d.value)
      .join(", ");
    addCorrectionUnique(corrections, seenFields, {
      field: "Font Paragraf Campuran",
      issue: `Template mencampur font (${fontFamily} ${(fontMode.topShare * 100).toFixed(0)}%, serta ${minorFonts}).`,
      resolution: `Diseragamkan ke font dominan template: ${fontFamily}.`,
    });
  } else if (hasThemeFontNoise) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Theme Font Override",
      issue: "Sebagian teks template masih terikat Theme Font Office (+Body/+Headings).",
      resolution: `Dikunci eksplisit ke ${fontFamily} ${fontSizePt} pt agar konsisten di semua perangkat.`,
    });
  }

  if ((sizeMode.distinctValues.length ?? 0) > 1 && sizeMode.topShare < 0.9) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Ukuran Font Isi Bervariasi",
      issue: `Ukuran teks isi bercampur (${sizeMode.distinctValues
        .slice(0, 3)
        .map((d) => `${d.value} pt`)
        .join(", ")}).`,
      resolution: `Diseragamkan mengikuti mayoritas teks isi (${fontSizePt} pt).`,
    });
  }

  if ((spacingMode.distinctValues.length ?? 0) > 1 && spacingMode.topShare < 0.9) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Spasi Baris Tidak Konsisten",
      issue: `Paragraf isi mencampur spasi ${spacingMode.distinctValues
        .slice(0, 3)
        .map((d) => `${d.value}x`)
        .join(" dan ")}.`,
      resolution: `Dipilih spasi baris dominan (${lineSpacing}x).`,
    });
  }

  const justifyMode = weightedMode(justifyVotes);
  const bothWeight =
    justifyMode.distinctValues.find((d) => d.value === "both")?.weight ?? 0;
  const bothShare = justifyMode.totalWeight > 0 ? bothWeight / justifyMode.totalWeight : 1;
  const explicitJustifyMode = weightedMode(explicitJustifyVotes);
  const explicitBothWeight =
    explicitJustifyMode.distinctValues.find((d) => d.value === "both")?.weight ?? 0;
  const explicitBothShare =
    explicitJustifyMode.totalWeight > 0
      ? explicitBothWeight / explicitJustifyMode.totalWeight
      : 0;
  const justifyBody =
    justifyMode.totalWeight === 0
      ? normalJc
        ? normalJc === "both" || normalJc === "distribute"
        : true
      : bothShare >= 0.45 || (explicitBothShare >= 0.5 && explicitBothWeight >= 600);

  if (justifyMode.totalWeight > 0 && ((bothShare >= 0.12 && bothShare < 0.88) || (bothShare < 0.45 && justifyBody))) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Perataan Paragraf Isi",
      issue:
        bothShare < 0.45 && justifyBody
          ? `${explicitBothParaCount} paragraf utama rata kanan-kiri (Justify), sementara paragraf lain belum diseragamkan.`
          : `Sebagian paragraf rata kanan-kiri (${(bothShare * 100).toFixed(0)}%) dan sebagian rata kiri (${(
              (1 - bothShare) *
              100
            ).toFixed(0)}%).`,
      resolution: justifyBody
        ? "Dipilih Justify (rata kanan-kiri) sesuai pola utama laporan."
        : "Dipilih rata kiri (Align Left) mengikuti mayoritas template.",
    });
  }

  // First-line indent resolution with Tab-indent conversion & post-heading style detection
  const continuationIndentMode = weightedMode(continuationIndentPositiveVotes);
  const indentMode =
    continuationIndentPositiveVotes.length >= 1
      ? continuationIndentMode
      : weightedMode(indentPositiveVotes);
  const indentedRatio = longBodyCount > 0 ? longIndentedCount / longBodyCount : 0;
  let firstLineIndentCm = normalFirstLineCm ?? 0;
  let noFirstLineIndentAfterHeading = false;
  if (
    indentMode.value &&
    (indentedRatio >= 0.28 || continuationIndentPositiveVotes.length >= 1)
  ) {
    firstLineIndentCm = indentMode.value;
    const flushAfterHeadingCount = firstAfterHeadingIndents.filter((v) => !v).length;
    const indentedSubseqCount = subsequentBodyIndents.filter((v) => v).length;
    const continuationPositiveCount = subsequentBodyIndentValues.filter((value) => value > 0.3).length;
    const firstAfterHeadingAvg =
      firstAfterHeadingIndentValues.length > 0
        ? firstAfterHeadingIndentValues.reduce((sum, value) => sum + value, 0) /
          firstAfterHeadingIndentValues.length
        : 0;
    const continuationAvg =
      subsequentBodyIndentValues.length > 0
        ? subsequentBodyIndentValues.reduce((sum, value) => sum + value, 0) /
          subsequentBodyIndentValues.length
        : 0;
    if (
      firstAfterHeadingIndents.length >= 1 &&
      continuationPositiveCount >= 1 &&
      firstAfterHeadingAvg <= 0.3 &&
      continuationAvg > 0.3 &&
      ((subsequentBodyIndents.length >= 1 &&
        indentedSubseqCount / subsequentBodyIndents.length >= 0.7) ||
        (firstAfterHeadingIndents.length >= 1 &&
          flushAfterHeadingCount / firstAfterHeadingIndents.length >= 0.75))
    ) {
      noFirstLineIndentAfterHeading = true;
    }
    if (!noFirstLineIndentAfterHeading && longUnindentedCount > 0 && indentedRatio < 0.88) {
      addCorrectionUnique(corrections, seenFields, {
        field: "Indentasi Paragraf Tidak Merata",
        issue: `${longIndentedCount} paragraf memakai indentasi awal (±${firstLineIndentCm} cm), sedangkan ${longUnindentedCount} paragraf panjang rata kiri.`,
        resolution: `Semua paragraf narasi diseragamkan ke First Line Indent ${firstLineIndentCm} cm.`,
      });
    }
  } else if (longBodyCount > 0 && indentedRatio < 0.28) {
    firstLineIndentCm = 0;
    if (indentedRatio > 0.08 && spaceAfterPt >= 6) {
      addCorrectionUnique(corrections, seenFields, {
        field: "Campuran Block & Indentasi",
        issue: `Template memakai spasi antar-paragraf (${spaceAfterPt} pt), namun ${longIndentedCount} paragraf tetap memakai indentasi awal.`,
        resolution: "Diseragamkan ke gaya paragraf blok (0 cm indent) agar rapi.",
      });
    }
  }

  if (manualTabBodyCount > 0) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Tab Manual di Awal Paragraf",
      issue: `${manualTabBodyCount} paragraf isi memakai tombol Tab manual untuk menjorokkan baris pertama.`,
      resolution: `Dikonversi menjadi properti First Line Indent otomatis (${firstLineIndentCm || 1.27} cm).`,
    });
  }

  // 4. Analyze headings H1, H2, H3, H4 (excluding trailing meta instructions)
  const h1Blocks = contentBlocks.filter((b) => b.role === "h1");
  const h2Blocks = contentBlocks.filter((b) => b.role === "h2");
  const h3Blocks = contentBlocks.filter((b) => b.role === "h3");
  const h4Blocks = contentBlocks.filter((b) => b.role === "h4");

  const collectHeadingSizes = (hBlocks: typeof blocks): Array<{ value: number; weight: number }> => {
    const votes: Array<{ value: number; weight: number }> = [];
    for (const blk of hBlocks) {
      const pProps = getEffectiveParagraphProps(blk.el, blk.pStyleVal, styleCtx);
      const metrics = measureParagraphTextMetrics(
        blk.el,
        blk.pStyleVal,
        styleCtx,
        pProps.pPrRPr,
        true
      );
      if (metrics.dominantSizePt) {
        votes.push({ value: metrics.dominantSizePt, weight: Math.max(1, blk.text.length) });
      }
    }
    return votes;
  };

  const h1SizeVotes = collectHeadingSizes(h1Blocks);
  const h2SizeVotes = collectHeadingSizes(h2Blocks);
  const h3SizeVotes = collectHeadingSizes(h3Blocks);
  const h4SizeVotes = collectHeadingSizes(h4Blocks);

  const rawH1Mode = weightedMode(h1SizeVotes);
  const rawH2Mode = weightedMode(h2SizeVotes);
  const rawH3Mode = weightedMode(h3SizeVotes);
  const rawH4Mode = weightedMode(h4SizeVotes);

  let h1Pt =
    rawH1Mode.value ??
    resolveStyleProp(styleCtx, "Heading1", "sizePt") ??
    fontSizePt;
  let h2Pt =
    rawH2Mode.value ??
    resolveStyleProp(styleCtx, "Heading2", "sizePt") ??
    fontSizePt;
  let h3Pt =
    rawH3Mode.value ??
    resolveStyleProp(styleCtx, "Heading3", "sizePt") ??
    fontSizePt;
  let h4Pt =
    rawH4Mode.value ??
    resolveStyleProp(styleCtx, "Heading4", "sizePt") ??
    h3Pt;
  if (autoCorrect) {
    h1Pt = roundHalfPt(h1Pt);
    h2Pt = roundHalfPt(Math.min(h1Pt, h2Pt) < fontSizePt ? fontSizePt : h2Pt);
    h3Pt = roundHalfPt(
      rawH3Mode.value ??
        resolveStyleProp(styleCtx, "Heading3", "sizePt") ??
        Math.min(h2Pt, fontSizePt)
    );
    h4Pt = roundHalfPt(
      rawH4Mode.value ??
        resolveStyleProp(styleCtx, "Heading4", "sizePt") ??
        h3Pt
    );
  }

  if ((rawH1Mode.distinctValues.length ?? 0) > 1 && rawH1Mode.topShare < 0.85) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Ukuran Heading 1 Tidak Seragam",
      issue: `Heading level 1 menggunakan ukuran berbeda (${rawH1Mode.distinctValues
        .map((d) => `${d.value} pt`)
        .join(", ")}).`,
      resolution: `Diseragamkan ke ukuran Heading 1 dominan (${h1Pt} pt).`,
    });
  }

  if (autoCorrect && h3Pt < fontSizePt) {
    const oldH3 = h3Pt;
    h3Pt = fontSizePt;
    addCorrectionUnique(corrections, seenFields, {
      field: "Hierarki Heading 3 Terbalik",
      issue: `Ukuran Heading 3 (${oldH3} pt) lebih kecil daripada teks isi (${fontSizePt} pt).`,
      resolution: `Diperbaiki ke ${h3Pt} pt minimal sejajar teks isi.`,
    });
  }
  if (autoCorrect && h2Pt < h3Pt) {
    const oldH2 = h2Pt;
    h2Pt = h3Pt;
    addCorrectionUnique(corrections, seenFields, {
      field: "Hierarki Heading 2 Terbalik",
      issue: `Ukuran Heading 2 (${oldH2} pt) lebih kecil daripada Heading 3 (${h3Pt} pt).`,
      resolution: `Dinaikkan ke ${h2Pt} pt untuk menjaga urutan H2 ≥ H3.`,
    });
  }
  if (autoCorrect && h1Pt < h2Pt) {
    const oldH1 = h1Pt;
    h1Pt = h2Pt;
    addCorrectionUnique(corrections, seenFields, {
      field: "Hierarki Heading 1 Terbalik",
      issue: `Ukuran Heading 1 (${oldH1} pt) lebih kecil daripada Heading 2 (${h2Pt} pt).`,
      resolution: `Dinaikkan ke ${h1Pt} pt agar H1 ≥ H2 ≥ H3.`,
    });
  }

  // H1 alignment, uppercase, bold, color, pageBreak
  let h1CenterVotes = 0;
  let h1UpperVotes = 0;
  let h1BoldVotes = 0;
  let h1BreakVotes = 0;
  let h1BreakEligible = 0;
  const h1ColorVotes: Array<{ value: string; weight: number }> = [];

  const blockIndexMap = new Map(blocks.map((b, idx) => [b, idx]));
  for (let i = 0; i < h1Blocks.length; i++) {
    const blk = h1Blocks[i];
    const pProps = getEffectiveParagraphProps(blk.el, blk.pStyleVal, styleCtx);
    const metrics = measureParagraphTextMetrics(
      blk.el,
      blk.pStyleVal,
      styleCtx,
      pProps.pPrRPr,
      true
    );
    if (pProps.jc === "center") h1CenterVotes++;
    const txtUpper =
      metrics.hasCaps || (/[A-Za-z]/.test(blk.text) && blk.text === blk.text.toUpperCase());
    if (txtUpper) h1UpperVotes++;
    const styleBold = resolveStyleProp(styleCtx, blk.pStyleVal, "bold") === true;
    if (isParagraphBold(blk.el, styleBold)) h1BoldVotes++;
    if (metrics.dominantColor) {
      h1ColorVotes.push({ value: metrics.dominantColor, weight: 1 });
    }
    if (i > 0) {
      h1BreakEligible++;
      let hasBreakBefore = pProps.pageBreakBefore || blk.precededBySectionBreak;
      const pos = blockIndexMap.get(blk) ?? -1;
      for (let k = pos - 1; !hasBreakBefore && k >= Math.max(0, pos - 3); k--) {
        const prev = blocks[k];
        if (!prev) break;
        if (hasExplicitPageBreak(prev.el)) {
          hasBreakBefore = true;
          break;
        }
        if (prev.role !== "empty") break;
      }
      if (hasBreakBefore) {
        h1BreakVotes++;
      }
    }
  }

  const h1Count = h1Blocks.length;
  const styleH1Jc = resolveStyleProp(styleCtx, "Heading1", "jc");
  const styleH1Bold = resolveStyleProp(styleCtx, "Heading1", "bold");
  const styleH1Caps = resolveStyleProp(styleCtx, "Heading1", "caps");
  const h1Center =
    h1Count > 0
      ? h1CenterVotes / h1Count >= 0.45
      : styleH1Jc
        ? styleH1Jc === "center"
        : true;
  const h1Uppercase =
    h1Count > 0
      ? h1UpperVotes / h1Count >= 0.5
      : styleH1Caps !== undefined
        ? styleH1Caps
        : true;
  const h1Bold =
    h1Count > 0
      ? h1BoldVotes / h1Count >= 0.5
      : styleH1Bold !== undefined
        ? styleH1Bold
        : true;
  const h1PageBreak =
    h1BreakEligible > 0 ? h1BreakVotes / h1BreakEligible >= 0.45 : hasCoverPage;

  const h1ColorMode = weightedMode(h1ColorVotes);
  const h1Color =
    h1ColorMode.value && h1ColorMode.totalWeight >= Math.max(1, Math.floor(h1Count * 0.5))
      ? h1ColorMode.value
      : undefined;

  if (h1Count > 1 && h1CenterVotes > 0 && h1CenterVotes < h1Count) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Perataan Heading 1 Campuran",
      issue: `${h1CenterVotes} dari ${h1Count} judul bab rata tengah, sisanya rata kiri.`,
      resolution: h1Center
        ? "Judul bab diseragamkan rata tengah (Center)."
        : "Judul bab diseragamkan rata kiri.",
    });
  }

  // Check H3/H4 subheading indentation pattern
  const subHeadings = [...h3Blocks, ...h4Blocks];
  let indentedSubCount = 0;
  for (const sh of subHeadings) {
    const pProps = getEffectiveParagraphProps(sh.el, sh.pStyleVal, styleCtx);
    if (pProps.leftIndTwip >= 200) indentedSubCount++;
  }
  const indentSubheadings =
    subHeadings.length >= 1 && indentedSubCount / subHeadings.length >= 0.5;
  const subBodyIndentMode = weightedMode(subheadingBodyLefts);
  const indentBodyUnderSubheadings =
    indentSubheadings && subBodyIndentMode.value === 1;

  // Heading spacing (H1..H3) and chapter numbering style
  const h1BeforeVotes: Array<{ value: number; weight: number }> = [];
  const h1AfterVotes: Array<{ value: number; weight: number }> = [];
  const BAB_ONLY_LINE_RE = /^(?:BAB|CHAPTER|BAGIAN)\s+(?:\d+|[IVXLCDM]+)\s*$/i;
  const h1ContentForSpacing = h1Blocks.filter(
    (b) =>
      !FRONT_MATTER_BOILERPLATE_HEADING_RE.test(b.text.trim()) &&
      !/^DAFTAR\s+(?:ISI|TABEL|GAMBAR|RUMUS|LAMPIRAN)\b/i.test(b.text.trim())
  );
  const h1SpacingPool =
    h1ContentForSpacing.length > 0 ? h1ContentForSpacing : h1Blocks;
  const hasNonSplitH1 = h1SpacingPool.some((b) => !BAB_ONLY_LINE_RE.test(b.text.trim()));
  for (let i = 0; i < h1SpacingPool.length; i++) {
    const blk = h1SpacingPool[i];
    const pProps = getEffectiveParagraphProps(blk.el, blk.pStyleVal, styleCtx);
    const pPr = findDirectChild(blk.el, "pPr");
    const spEl = pPr ? findDirectChild(pPr, "spacing") : null;
    const hasExplicitOrStyledBefore =
      getWAttr(spEl, "before") !== null ||
      resolveStyleProp(styleCtx, blk.pStyleVal, "spaceBeforePt") !== undefined;
    const w = Math.max(1, blk.text.length);
    if ((!blk.precededBySectionBreak && !pProps.pageBreakBefore) || hasExplicitOrStyledBefore) {
      h1BeforeVotes.push({ value: pProps.spaceBeforePt, weight: w });
    }
    const isSplitBabMarker =
      hasNonSplitH1 &&
      BAB_ONLY_LINE_RE.test(blk.text.trim()) &&
      i + 1 < h1SpacingPool.length &&
      blocks.indexOf(h1SpacingPool[i + 1]) - blocks.indexOf(blk) <= 2;
    if (!isSplitBabMarker) {
      h1AfterVotes.push({ value: pProps.spaceAfterPt, weight: w });
    }
  }
  const collectSpacingVotes = (
    hBlocks: typeof blocks
  ): { before?: number; after?: number } => {
    const bv: Array<{ value: number; weight: number }> = [];
    const av: Array<{ value: number; weight: number }> = [];
    for (const blk of hBlocks) {
      const pProps = getEffectiveParagraphProps(blk.el, blk.pStyleVal, styleCtx);
      const w = Math.max(1, blk.text.length);
      bv.push({ value: pProps.spaceBeforePt, weight: w });
      av.push({ value: pProps.spaceAfterPt, weight: w });
    }
    return {
      before: weightedMode(bv).value,
      after: weightedMode(av).value,
    };
  };
  const getDirectStyleSpacingPt = (
    styleId: string
  ): { before?: number; after?: number } => {
    if (!stylesDoc) return {};
    for (const st of Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style"))) {
      if ((getWAttr(st, "styleId") ?? "").toLowerCase() === styleId.toLowerCase()) {
        const pPr = findDirectChild(st, "pPr");
        const sp = pPr ? findDirectChild(pPr, "spacing") : null;
        if (!sp) return {};
        const b = getWAttr(sp, "before");
        const a = getWAttr(sp, "after");
        return {
          before: b !== null && Number.isFinite(Number(b)) ? Math.round((Number(b) / 20) * 10) / 10 : undefined,
          after: a !== null && Number.isFinite(Number(a)) ? Math.round((Number(a) / 20) * 10) / 10 : undefined,
        };
      }
    }
    return {};
  };
  const h1StyleSp = getDirectStyleSpacingPt("Heading1");
  const h2StyleSp = getDirectStyleSpacingPt("Heading2");
  const h3StyleSp = getDirectStyleSpacingPt("Heading3");
  const frontMatterAfterVotes: Array<{ value: number; weight: number }> = [];
  for (const blk of blocks) {
    if (blk.role !== "h1" && blk.role !== "toc-heading") continue;
    const t = blk.text.trim();
    if (
      !FRONT_MATTER_BOILERPLATE_HEADING_RE.test(t) &&
      !/^DAFTAR\s+(?:ISI|TABEL|GAMBAR|RUMUS|LAMPIRAN|PUSTAKA)\b/i.test(t) &&
      !/^LAMPIRAN$/i.test(t)
    ) {
      continue;
    }
    const pProps = getEffectiveParagraphProps(blk.el, blk.pStyleVal, styleCtx);
    frontMatterAfterVotes.push({
      value: pProps.spaceAfterPt,
      weight: Math.max(1, blk.text.length),
    });
  }
  const frontMatterAfterPt = weightedMode(frontMatterAfterVotes).value;
  const h2SpVotes = collectSpacingVotes(h2Blocks);
  const h3SpVotes = collectSpacingVotes(h3Blocks);
  const h1BeforePt =
    h1StyleSp.before ??
    weightedMode(h1BeforeVotes).value ??
    resolveStyleProp(styleCtx, "Heading1", "spaceBeforePt");
  const h1AfterPt =
    weightedMode(h1AfterVotes).value ??
    h1StyleSp.after ??
    resolveStyleProp(styleCtx, "Heading1", "spaceAfterPt");
  const h2BeforePt =
    h2StyleSp.before ??
    h2SpVotes.before ??
    resolveStyleProp(styleCtx, "Heading2", "spaceBeforePt");
  const h2AfterPt =
    h2SpVotes.after ??
    h2StyleSp.after ??
    resolveStyleProp(styleCtx, "Heading2", "spaceAfterPt");
  const h3BeforePt =
    h3StyleSp.before ??
    h3SpVotes.before ??
    resolveStyleProp(styleCtx, "Heading3", "spaceBeforePt");
  const h3AfterPt =
    h3SpVotes.after ??
    h3StyleSp.after ??
    resolveStyleProp(styleCtx, "Heading3", "spaceAfterPt");
  const chapterNumbering = detectChapterNumbering(stylesDoc, numberingDoc, h1Blocks);
  const { h2HangingCm, h3HangingCm } = detectSubheadingHangingCm(
    stylesDoc,
    numberingDoc,
    h2Blocks,
    h3Blocks
  );

  // List spacing and spaceAfter (skipping meta instructions)
  const listBlocks = contentBlocks.filter((b) => b.role === "list");
  const listSpacingVotes: Array<{ value: number; weight: number }> = [];
  const listAfterVotes: Array<{ value: number; weight: number }> = [];
  for (const lb of listBlocks) {
    const pProps = getEffectiveParagraphProps(lb.el, lb.pStyleVal, styleCtx);
    const w = Math.max(1, lb.text.length);
    listSpacingVotes.push({ value: pProps.lineSpacing, weight: w });
    listAfterVotes.push({ value: pProps.spaceAfterPt, weight: w });
  }
  const styleListLine = resolveStyleProp(styleCtx, "ListParagraph", "lineSpacing");
  const styleListAfter = resolveStyleProp(styleCtx, "ListParagraph", "spaceAfterPt");
  const listLineSpacing =
    weightedMode(listSpacingVotes).value ??
    (styleListLine !== undefined ? snapLineSpacing(styleListLine) : undefined);
  const listSpaceAfterPt =
    weightedMode(listAfterVotes).value ?? styleListAfter;
  const extractedListRule =
    listLineSpacing !== undefined || listSpaceAfterPt !== undefined
      ? {
          ...(listLineSpacing !== undefined ? { lineSpacing: listLineSpacing } : {}),
          ...(listSpaceAfterPt !== undefined ? { spaceAfterPt: listSpaceAfterPt } : {}),
        }
      : undefined;

  // 5. Bibliography properties
  const bibBlocks = blocks.filter(
    (b) =>
      b.role === "bibliography" &&
      !/^(DAFTAR PUSTAKA|REFERENCES|WORKS CITED|BIBLIOGRAPHY)\b/i.test(b.text)
  );
  const bibSizeVotes: Array<{ value: number; weight: number }> = [];
  const bibSpacingVotes: Array<{ value: number; weight: number }> = [];
  const bibAfterVotes: Array<{ value: number; weight: number }> = [];
  for (const b of bibBlocks) {
    const pProps = getEffectiveParagraphProps(b.el, b.pStyleVal, styleCtx);
    const metrics = measureParagraphTextMetrics(b.el, b.pStyleVal, styleCtx, pProps.pPrRPr, true);
    const w = Math.max(1, b.text.length);
    if (metrics.dominantSizePt) bibSizeVotes.push({ value: metrics.dominantSizePt, weight: w });
    bibSpacingVotes.push({ value: pProps.lineSpacing, weight: w });
    bibAfterVotes.push({ value: pProps.spaceAfterPt, weight: w });
  }
  const bibHeadingBlk = blocks.find(
    (b) =>
      b.role === "h1" &&
      /^(DAFTAR PUSTAKA|REFERENCES|WORKS CITED|BIBLIOGRAPHY)\b/i.test(b.text)
  );
  let bibPageBreakBefore = true;
  if (bibHeadingBlk) {
    const bp = getEffectiveParagraphProps(bibHeadingBlk.el, bibHeadingBlk.pStyleVal, styleCtx);
    const bibPos = blockIndexMap.get(bibHeadingBlk) ?? -1;
    const prev = bibPos > 0 ? blocks[bibPos - 1] : null;
    bibPageBreakBefore =
      bp.pageBreakBefore ||
      bibHeadingBlk.precededBySectionBreak ||
      Boolean(prev && hasExplicitPageBreak(prev.el));
  }

  // 6. Table header shading, border style & font size (skip cover, signature/approval & meta tables)
  const tableBlocks: typeof contentBlocks = [];
  let activeTableHeading = "";
  for (const blk of contentBlocks) {
    if (blk.role === "h1" || blk.role === "h2" || blk.role === "toc-heading") {
      activeTableHeading = blk.text;
    } else if (blk.role === "table") {
      if (!isSignatureOrApprovalTable(blk.el, activeTableHeading)) {
        tableBlocks.push(blk);
      }
    }
  }
  const headerFillVotes: Array<{ value: string; weight: number }> = [];
  const tableSizeVotes: Array<{ value: number; weight: number }> = [];
  const tableBorderColorVotes: Array<{ value: string; weight: number }> = [];
  const normalizeBorderHex = (rawColor: string | null): string | null => {
    const c = (rawColor ?? "").trim();
    if (!c || c.toLowerCase() === "auto") return "000000";
    return /^[0-9A-Fa-f]{6}$/.test(c) ? c.toUpperCase() : null;
  };
  let apaHorizBorderTables = 0;
  for (const tblBlk of tableBlocks) {
    const rows = findDirectChildren(tblBlk.el, "tr");
    if (rows.length <= 1) continue;
    const tblPrEl = findDirectChild(tblBlk.el, "tblPr");
    const tblBordersEl = tblPrEl ? findDirectChild(tblPrEl, "tblBorders") : null;
    if (tblBordersEl) {
      for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
        const bEl = findDirectChild(tblBordersEl, side);
        const v = getWAttr(bEl, "val");
        if (v && v !== "none" && v !== "nil") {
          const normColor = normalizeBorderHex(getWAttr(bEl, "color"));
          if (normColor) tableBorderColorVotes.push({ value: normColor, weight: 4 });
        }
      }
    }
    const headerCells = findDirectChildren(rows[0], "tc");
    for (const tc of headerCells) {
      const tcPr = findDirectChild(tc, "tcPr");
      const shd = tcPr ? findDirectChild(tcPr, "shd") : null;
      const fill = (getWAttr(shd, "fill") ?? "").toUpperCase();
      if (fill && fill !== "AUTO" && fill !== "CLEAR" && fill !== "FFFFFF" && fill !== "NONE") {
        headerFillVotes.push({ value: fill, weight: 1 });
      } else {
        headerFillVotes.push({ value: "none", weight: 1 });
      }
    }
    let hasHoriz = false;
    let hasVert = false;
    for (const tr of rows) {
      for (const tc of findDirectChildren(tr, "tc")) {
        const tcPr = findDirectChild(tc, "tcPr");
        const tcb = tcPr ? findDirectChild(tcPr, "tcBorders") : null;
        if (!tcb) continue;
        for (const s of ["top", "bottom", "insideH"]) {
          const bEl = findDirectChild(tcb, s);
          const v = getWAttr(bEl, "val");
          if (v && v !== "none" && v !== "nil") {
            hasHoriz = true;
            const normColor = normalizeBorderHex(getWAttr(bEl, "color"));
            if (normColor) tableBorderColorVotes.push({ value: normColor, weight: 1 });
          }
        }
        for (const s of ["left", "right", "insideV"]) {
          const bEl = findDirectChild(tcb, s);
          const v = getWAttr(bEl, "val");
          if (v && v !== "none" && v !== "nil") {
            hasVert = true;
            const normColor = normalizeBorderHex(getWAttr(bEl, "color"));
            if (normColor) tableBorderColorVotes.push({ value: normColor, weight: 1 });
          }
        }
      }
    }
    if (hasHoriz && !hasVert) apaHorizBorderTables++;

    const ps = tblBlk.el.getElementsByTagNameNS(W_NS, "p");
    for (let i = 0; i < ps.length; i++) {
      const pStyle = getParagraphPStyleVal(ps[i]);
      const metrics = measureParagraphTextMetrics(ps[i], pStyle, styleCtx, null, true);
      const len = getParagraphText(ps[i]).trim().length;
      if (metrics.dominantSizePt && len > 0) {
        tableSizeVotes.push({ value: metrics.dominantSizePt, weight: len });
      }
    }
  }
  const fillMode = weightedMode(headerFillVotes);
  const tableBorderColor = weightedMode(tableBorderColorVotes).value;
  const tableBorderStyle: "grid" | "apa-horizontal" | undefined =
    tableBlocks.length > 0 && apaHorizBorderTables >= Math.ceil(tableBlocks.length / 2)
      ? "apa-horizontal"
      : undefined;
  const headerFill =
    fillMode.value ?? (autoCorrect ? (tableBorderStyle === "apa-horizontal" ? "none" : "EAEAEA") : "none");
  const headerFillResolutionLabel =
    headerFill.toLowerCase() === "none" ? "tanpa warna header (polos)" : `#${headerFill}`;
  if (autoCorrect && tableBlocks.length >= 2 && fillMode.distinctValues.length > 1 && fillMode.topShare < 0.85) {
    addCorrectionUnique(corrections, seenFields, {
      field: "Warna Header Tabel Beragam",
      issue: `Tabel data pada template memiliki variasi shading baris header (${fillMode.distinctValues
        .slice(0, 3)
        .map((d) => (d.value.toLowerCase() === "none" ? "polos" : `#${d.value}`))
        .join(", ")}).`,
      resolution: `Seluruh tabel diseragamkan ke ${headerFillResolutionLabel}.`,
    });
  }
  const tableFontSizePt =
    weightedMode(tableSizeVotes).value ?? (fontSizePt >= 12 ? 10 : Math.max(9, fontSizePt - 1));

  const h3Italic =
    resolveStyleProp(styleCtx, "Heading3", "italic") === true ||
    (h3Blocks.length > 0 &&
      h3Blocks.every((b) => resolveStyleProp(styleCtx, b.pStyleVal, "italic") === true));
  const abstractBodyBlks = blocks.filter(
    (b) => b.role === "abstract-body" && !/^Keywords\s*:/i.test(b.text)
  );
  const abstractNoIndent =
    abstractBodyBlks.length > 0 &&
    abstractBodyBlks.every(
      (b) => getEffectiveParagraphProps(b.el, b.pStyleVal, styleCtx).firstLineCm <= 0.1
    );
  const hasApaCaptionStyle =
    tableBorderStyle === "apa-horizontal" ||
    blocks.some((b) => b.role === "apa-caption-title" || b.role === "apa-note") ||
    (!justifyBody &&
      blocks.some((c) => c.role === "caption" && /^(?:Table|Figure)\s+\d+\s*$/i.test(c.text)));

  // 7. Caption properties (fontSizePt, bold, spaceBeforePt, spaceAfterPt, lineSpacing)
  const captionBlocks = contentBlocks.filter((b) => b.role === "caption");
  const capSizeVotes: Array<{ value: number; weight: number }> = [];
  const capBoldVotes: Array<{ value: number; weight: number }> = [];
  const capBeforeVotes: Array<{ value: number; weight: number }> = [];
  const capAfterVotes: Array<{ value: number; weight: number }> = [];
  const capSpacingVotes: Array<{ value: number; weight: number }> = [];
  let directCapStyleSizePt: number | undefined;
  if (stylesDoc) {
    for (const st of Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style"))) {
      if ((getWAttr(st, "styleId") ?? "").toLowerCase() === "caption") {
        const stRPr = findDirectChild(st, "rPr");
        const stSzRaw = getWAttr(stRPr ? findDirectChild(stRPr, "sz") : null, "val");
        if (stSzRaw !== null && Number.isFinite(Number(stSzRaw)) && Number(stSzRaw) > 0) {
          directCapStyleSizePt = Number(stSzRaw) / 2;
        }
        break;
      }
    }
  }
  for (const cap of captionBlocks) {
    const pProps = getEffectiveParagraphProps(cap.el, cap.pStyleVal, styleCtx);
    const w = Math.max(1, cap.text.length);
    const paraExplicitSzRaw = getWAttr(
      pProps.pPrRPr ? findDirectChild(pProps.pPrRPr, "sz") : null,
      "val"
    );
    const capRunSzVotes: Array<{ value: number; weight: number }> = [];
    for (const r of getParagraphVisibleRuns(cap.el)) {
      const rTxt = getRunText(r);
      if (!rTxt.trim()) continue;
      const rPr = findDirectChild(r, "rPr");
      const rSzRaw = getWAttr(rPr ? findDirectChild(rPr, "sz") : null, "val") ?? paraExplicitSzRaw;
      if (rSzRaw !== null && Number.isFinite(Number(rSzRaw)) && Number(rSzRaw) > 0) {
        capRunSzVotes.push({ value: Number(rSzRaw) / 2, weight: rTxt.trim().length });
      }
    }
    const explicitCapParaSize = weightedMode(capRunSzVotes).value;
    if (explicitCapParaSize !== undefined) {
      capSizeVotes.push({ value: explicitCapParaSize, weight: w });
    }
    const styleBold = resolveStyleProp(styleCtx, cap.pStyleVal, "bold") === true;
    capBoldVotes.push({ value: isParagraphBold(cap.el, styleBold) ? 1 : 0, weight: w });
    capBeforeVotes.push({ value: pProps.spaceBeforePt, weight: w });
    capAfterVotes.push({ value: pProps.spaceAfterPt, weight: w });
    capSpacingVotes.push({ value: pProps.lineSpacing, weight: w });
  }
  const styleCapBold = resolveStyleProp(styleCtx, "Caption", "bold");
  const styleCapBefore = resolveStyleProp(styleCtx, "Caption", "spaceBeforePt");
  const styleCapAfter = resolveStyleProp(styleCtx, "Caption", "spaceAfterPt");
  const styleCapSpacing = resolveStyleProp(styleCtx, "Caption", "lineSpacing");

  const captionFontSizePt =
    weightedMode(capSizeVotes).value ?? directCapStyleSizePt ?? fontSizePt;
  const capBoldMode = weightedMode(capBoldVotes).value;
  const captionBold =
    capBoldMode !== undefined
      ? capBoldMode === 1
      : styleCapBold !== undefined
        ? styleCapBold
        : undefined;
  const captionSpaceBeforePt = weightedMode(capBeforeVotes).value ?? styleCapBefore;
  const captionSpaceAfterPt = weightedMode(capAfterVotes).value ?? styleCapAfter;
  const captionLineSpacing =
    weightedMode(capSpacingVotes).value ??
    (styleCapSpacing !== undefined ? snapLineSpacing(styleCapSpacing) : undefined);

  // Build final FormatRule mirroring template
  const cleanName = normalizeCleanTemplateName(file.name);
  const isIndonesianTemplate = isIndonesianText(
    blocks
      .filter((b) =>
        ["body", "list", "abstract-body", "caption", "h1", "h2"].includes(b.role)
      )
      .map((b) => b.text)
  );
  const hasRomanFrontMatter = paginationPlan.sections.some(
    (s) => s.pgNumFmt === "lowerRoman" || s.pgNumFmt === "upperRoman"
  );
  const hasDecimalBody = paginationPlan.sections.some(
    (s) =>
      s.pgNumFmt === "decimal" ||
      Boolean(s.defaultFooter?.hasPageField) ||
      Boolean(s.defaultHeader?.hasPageField)
  );
  const hasFooterPageNum = paginationPlan.sections.some(
    (s) => Boolean(s.defaultFooter?.hasPageField) || Boolean(s.firstFooter?.hasPageField)
  );
  const hasHeaderPageNum = paginationPlan.sections.some(
    (s) => Boolean(s.defaultHeader?.hasPageField) || Boolean(s.firstHeader?.hasPageField)
  );
  const firstSec = paginationPlan.sections[0];
  const coverSuppressesNumbering = Boolean(
    hasCoverPage &&
      firstSec &&
      (firstSec.titlePg ||
        (!firstSec.defaultFooter?.hasPageField &&
          !firstSec.defaultHeader?.hasPageField))
  );
  const hasClassicChapterSplit = paginationPlan.sections.some(
    (s, idx) =>
      idx > 0 &&
      s.pgNumFmt === "decimal" &&
      s.titlePg &&
      Boolean(s.firstFooter?.hasPageField) &&
      Boolean(s.defaultHeader?.hasPageField) &&
      !s.defaultFooter?.hasPageField
  );
  const nonCoverRomanSec = paginationPlan.sections.find(
    (s, idx) =>
      (hasCoverPage ? idx > 0 : idx >= 0) &&
      (s.pgNumFmt === "lowerRoman" || s.pgNumFmt === "upperRoman")
  );
  const frontMatterStart: number | undefined = hasRomanFrontMatter
    ? nonCoverRomanSec?.pgNumStart != null
      ? nonCoverRomanSec.pgNumStart
      : hasCoverPage && firstSec && !firstSec.pgNumFmt && !firstSec.pgNumStart
        ? 1
        : undefined
    : undefined;
  const extractedPageNumbering: FormatRule["pageNumbering"] | undefined =
    hasRomanFrontMatter && hasDecimalBody
      ? {
          mode: "kampus",
          position: hasClassicChapterSplit
            ? "chapter-bottom-else-top-right"
            : "bottom-center",
          suppressCover: hasCoverPage,
          frontMatterRoman: true,
          ...(frontMatterStart !== undefined ? { frontMatterStart } : {}),
          restartBodyAtOne: true,
        }
      : hasClassicChapterSplit
        ? {
            mode: "kampus",
            position: "chapter-bottom-else-top-right",
            suppressCover: hasCoverPage,
            frontMatterRoman: hasRomanFrontMatter,
            ...(frontMatterStart !== undefined ? { frontMatterStart } : {}),
            restartBodyAtOne: true,
          }
        : hasHeaderPageNum && !hasFooterPageNum
        ? {
            mode: "international",
            position: "top-right",
            suppressCover: hasApaCaptionStyle ? false : coverSuppressesNumbering,
          }
        : hasFooterPageNum
          ? {
              mode: "standard",
              position: "bottom-center",
              suppressCover: coverSuppressesNumbering,
            }
          : undefined;

  const tocListsSelfHeading = blocks.some(
    (b) =>
      (b.role === "toc-entry" || b.role === "toc") &&
      /^\s*DAFTAR\s+ISI\b/i.test(b.text)
  );
  const includeTocSelfHeading =
    tocListsSelfHeading || extractedPageNumbering?.mode === "kampus";

  const extractedRule: FormatRule = {
    id: `custom-template-${Date.now()}`,
    name: `Template: ${cleanName}`,
    badge: "Dari Template",
    description: `${chosenPaperSpec?.paperLabel ?? paper}${columns === 2 ? " 2 Kolom" : ""} · Margin ${marginsCm.top}-${marginsCm.left}-${marginsCm.bottom}-${marginsCm.right} cm · ${fontFamily} ${fontSizePt}pt · Spasi ${lineSpacing}`,
    paper,
    ...(customPaperTwip ? { customPaperTwip } : {}),
    columns,
    ...(columnGapCm !== undefined ? { columnGapCm } : {}),
    marginsCm,
    ...(headerFooterCm ? { headerFooterCm } : {}),
    fontFamily,
    fontSizePt,
    lineSpacing,
    spaceAfterPt,
    justifyBody,
    firstLineIndentCm,
    ...(noFirstLineIndentAfterHeading ? { noFirstLineIndentAfterHeading: true } : {}),
    ...(abstractNoIndent ? { abstractNoIndent: true } : {}),
    ...(hasApaCaptionStyle ? { captionStyle: "apa" as const } : {}),
    hasCoverPage,
    ...(extractedPageNumbering ? { pageNumbering: extractedPageNumbering } : {}),
    toc: { includeSelfHeading: includeTocSelfHeading },
    headings: {
      h1Pt,
      h2Pt,
      h3Pt,
      h4Pt,
      h1Center,
      h1Uppercase,
      h1Bold,
      ...(h3Italic ? { h3Italic: true } : {}),
      h1PageBreak,
      ...(h1Color ? { h1Color } : {}),
      ...(h1BeforePt !== undefined ? { h1BeforePt } : {}),
      ...(h1AfterPt !== undefined ? { h1AfterPt } : {}),
      ...(h2BeforePt !== undefined ? { h2BeforePt } : {}),
      ...(h2AfterPt !== undefined ? { h2AfterPt } : {}),
      ...(h3BeforePt !== undefined ? { h3BeforePt } : {}),
      ...(h3AfterPt !== undefined ? { h3AfterPt } : {}),
      ...(frontMatterAfterPt !== undefined ? { frontMatterAfterPt } : {}),
      ...(h2HangingCm !== undefined ? { h2HangingCm } : {}),
      ...(h3HangingCm !== undefined ? { h3HangingCm } : {}),
      ...(chapterNumbering ? { chapterNumbering } : {}),
      indentSubheadings,
      indentBodyUnderSubheadings,
    },
    ...(extractedListRule ? { list: extractedListRule } : {}),
    bibliography: {
      fontSizePt: weightedMode(bibSizeVotes).value ?? fontSizePt,
      lineSpacing: weightedMode(bibSpacingVotes).value ?? Math.min(lineSpacing, 1.5),
      spaceAfterPt:
        weightedMode(bibAfterVotes).value ?? (spaceAfterPt === 0 ? 0 : 6),
      pageBreakBefore: bibPageBreakBefore,
    },
    table: {
      fontSizePt: tableFontSizePt,
      headerFill,
      ...(tableBorderStyle ? { borderStyle: tableBorderStyle } : {}),
      ...(tableBorderColor ? { borderColor: tableBorderColor } : {}),
    },
    caption: {
      fontSizePt: captionFontSizePt,
      ...(captionBold !== undefined ? { bold: captionBold } : {}),
      ...(captionSpaceBeforePt !== undefined ? { spaceBeforePt: captionSpaceBeforePt } : {}),
      ...(captionSpaceAfterPt !== undefined ? { spaceAfterPt: captionSpaceAfterPt } : {}),
      ...(captionLineSpacing !== undefined ? { lineSpacing: captionLineSpacing } : {}),
    },
    toleranceCm: 0.25,
    autoCorrectStructure: autoCorrect,
    ...(isIndonesianTemplate ? { italicizeForeignTerms: true } : {}),
  };

  // 8. Audit the reference template itself against the extracted rule to surface remaining dirty issues
  const selfAudit = await auditDocx(file, extractedRule);
  for (const issue of autoCorrect ? selfAudit.issues : []) {
    if (issue.id === "excess-empty-paragraphs") {
      addCorrectionUnique(corrections, seenFields, {
        field: "Baris Kosong Berlebih",
        issue: issue.title,
        resolution: "Dihapus otomatis saat Auto-Fix diterapkan pada laporan.",
      });
    } else if (issue.id === "direct-heading-override") {
      addCorrectionUnique(corrections, seenFields, {
        field: "Override Langsung pada Heading",
        issue: issue.detail,
        resolution: `Style & run heading akan disinkronkan ke H1 ${h1Pt} pt / H2 ${h2Pt} pt / H3 ${h3Pt} pt.`,
      });
    } else if (issue.id === "heading-level-jump") {
      addCorrectionUnique(corrections, seenFields, {
        field: "Lompatan Level Heading",
        issue: issue.title,
        resolution: "Struktur heading dinormalisasi ke hierarki berurutan saat Auto-Fix.",
      });
    } else if (issue.id === "foreign-italic") {
      addCorrectionUnique(corrections, seenFields, {
        field: "Istilah Asing (Huruf Miring)",
        issue: issue.title,
        resolution: "Kata/kalimat asing pada laporan otomatis dicetak miring sesuai EYD.",
      });
    } else if (issue.category === "font" && issue.severity === "error") {
      // Skip decorative-symbol-only mentions (e.g. Segoe UI Symbol checkmarks)
      const mentionsOnlyDecorative =
        issue.id === "font-family" &&
        issue.detail.includes("Segoe UI Symbol") &&
        !/(Arial|Calibri|Cambria|Comic Sans|Verdana|Tahoma|Georgia)/i.test(
          issue.detail.replace(fontFamily, "")
        );
      if (!mentionsOnlyDecorative) {
        addCorrectionUnique(corrections, seenFields, {
          field: "Penyimpangan Font/Ukuran",
          issue: issue.detail,
          resolution: `Diseragamkan ke ${fontFamily} ${fontSizePt} pt.`,
        });
      }
    } else if (
      (issue.category === "alignment" || issue.category === "spacing") &&
      !seenFields.has("Perataan & Spasi Template") &&
      !seenFields.has("Perataan Paragraf Isi")
    ) {
      addCorrectionUnique(corrections, seenFields, {
        field: "Perataan & Spasi Template",
        issue: issue.title,
        resolution: `Paragraf narasi diseragamkan ke spasi ${lineSpacing}x, indent ${firstLineIndentCm} cm.`,
      });
    } else if (issue.id === "headings") {
      addCorrectionUnique(corrections, seenFields, {
        field: "Konsistensi Gaya Heading",
        issue: issue.title,
        resolution: `Heading diseragamkan ke H1 ${h1Pt} pt / H2 ${h2Pt} pt / H3 ${h3Pt} pt saat Auto-Fix.`,
      });
    } else if (issue.id === "font-size-color") {
      addCorrectionUnique(corrections, seenFields, {
        field: "Warna / Ukuran Teks Tidak Seragam",
        issue: issue.detail,
        resolution: `Teks non-standar distandarkan ke ${fontFamily} ${fontSizePt} pt hitam.`,
      });
    } else if (!seenFields.has(issue.title)) {
      addCorrectionUnique(corrections, seenFields, {
        field: issue.title,
        issue: issue.detail,
        resolution: "Disesuaikan otomatis ke aturan utama template saat Auto-Fix.",
      });
    }
  }

  return {
    rule: extractedRule,
    templateFileName: file.name,
    templateScore: selfAudit.score,
    corrections: autoCorrect ? corrections : [],
    summary: {
      hasCoverPage,
      hasTableOfContents,
      hasBibliography,
      detectedHeadersFooters,
      headingCounts: {
        h1: h1Blocks.length,
        h2: h2Blocks.length,
        h3: h3Blocks.length,
        h4: h4Blocks.length,
      },
      sampleFont: fontFamily,
      sampleTableHeaderFill: headerFill,
    },
  };
}
