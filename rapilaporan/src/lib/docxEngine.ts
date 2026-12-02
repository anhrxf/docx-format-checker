import JSZip from "jszip";
import type {
  AuditIssue,
  AuditReport,
  FormatRule,
} from "@/types/format";
import {
  PPR_SEQUENCE,
  ROW_SEQUENCE,
  RPR_SEQUENCE,
  ResolvedStyleContext,
  SECTPR_SEQUENCE,
  STYLE_SEQUENCE,
  TBLPR_SEQUENCE,
  TCPR_SEQUENCE,
  TRPR_SEQUENCE,
  W_NS,
  applyRunFormatting,
  cleanSpacesInParagraph,
  clearHeadingStyle,
  clearRunStyleOverrides,
  clearThemeColorAttrs,
  clearThemeFontAttrs,
  cmToTwip,
  findDirectChild,
  findDirectChildren,
  getActiveNumPrInfo,
  getOrCreateFirstChild,
  getOrCreateOrderedChild,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasLeadingIndentTab,
  hasParagraphDrawing,
  isParagraphBold,
  mergeParagraphInto,
  parseBulletNumKeys,
  parseStylesContext,
  preserveAllWhitespaceInDoc,
  removeDirectChildren,
  removeWAttr,
  resolveStyleProp,
  setAlignment,
  setIndent,
  setSpacing,
  setWAttr,
  sortChildrenBySequence,
  stripLeadingIndentTab,
  stripTrailingPageBreak,
  twipToCm,
  uppercaseParagraphText,
} from "./ooxml";
import {
  ClassifiedBlock,
  TEMPLATE_NOTE_RE,
  TEMPLATE_PLACEHOLDER_RE,
  classifyDocumentBlocks,
  isManualListText,
} from "./docxClassifier";

const BAB_ONLY_RE = /^BAB\s+[IVX0-9]+\s*$/i;
const BIB_HEADING_RE =
  /^(?:(?:\d+|[IVX]+)\.?\s+)?(DAFTAR PUSTAKA|REFERENCES|WORKS CITED|BIBLIOGRAPHY)\s*:?\s*$/i;

function isColonLabelText(txt: string): boolean {
  return (
    /^[A-Za-z0-9_ ()/.-]{2,42}:\s+\S/.test(txt) &&
    txt.length < 115 &&
    !/[.!?]\s+[A-Z]/.test(txt)
  );
}

function isCodeItemTitleText(txt: string): boolean {
  return /^[A-Z]\d{1,2}\.\s+\S/.test(txt) && txt.length < 120;
}

function getBodyParagraphLayoutSpec(
  txt: string,
  hasSoftBreak: boolean,
  isFirstAfterHeading: boolean,
  rule: FormatRule
): {
  align: "left" | "both" | "center";
  useFirstLineIndent: boolean;
  checkAlignmentInAudit: boolean;
  checkIndentInAudit: boolean;
} {
  const isColonLabelLine = isColonLabelText(txt);
  const isTemplateNote = TEMPLATE_NOTE_RE.test(txt);
  const isTemplatePlaceholder = TEMPLATE_PLACEHOLDER_RE.test(txt);
  const isVeryShortStub = txt.length < 24;
  const isShortCodeTitle = isCodeItemTitleText(txt) && txt.length < 60;
  const skipIndentForHeadingRule =
    Boolean(rule.noFirstLineIndentAfterHeading) && isFirstAfterHeading;

  const align: "left" | "both" | "center" = isTemplatePlaceholder
    ? "center"
    : hasSoftBreak ||
        isColonLabelLine ||
        isTemplateNote ||
        (isVeryShortStub && txt.endsWith(":"))
      ? "left"
      : rule.justifyBody
        ? "both"
        : "left";

  const useFirstLineIndent =
    rule.firstLineIndentCm > 0 &&
    !hasSoftBreak &&
    !isVeryShortStub &&
    !isColonLabelLine &&
    !isShortCodeTitle &&
    !isTemplateNote &&
    !isTemplatePlaceholder &&
    !skipIndentForHeadingRule;

  return {
    align,
    useFirstLineIndent,
    checkAlignmentInAudit:
      txt.length >= 45 &&
      !hasSoftBreak &&
      !isColonLabelLine &&
      !isTemplateNote &&
      !isTemplatePlaceholder &&
      !(isVeryShortStub && txt.endsWith(":")),
    checkIndentInAudit:
      rule.firstLineIndentCm > 0 &&
      txt.length >= 45 &&
      !hasSoftBreak &&
      !isColonLabelLine &&
      !isShortCodeTitle &&
      !isTemplateNote &&
      !isTemplatePlaceholder,
  };
}

const WP_NS =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

const TABLE_HEADER_KEYWORDS_RE =
  /^(no|kode|id|aspek|indikator|metric|model|check|topik|entitas|use\s*case|unit\s*kerja|pihak|pertimbangan|aktor|tahap|manfaat|komponen|modul|jenis|kategori|bagian|peran|masalah|penyebab|dampak|akar\s*masalah|pertanyaan|jawaban|item|parameter|variabel|metode|kegiatan|tahapan|uraian|fitur|fungsi|atribut|attribute|entity|simbol|notasi|istilah)\b/i;

export function getBodyChildren(body: Element): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < body.childNodes.length; i++) {
    if (body.childNodes[i].nodeType === 1) {
      out.push(body.childNodes[i] as Element);
    }
  }
  return out;
}

export function getEffectivePaperDims(rule: FormatRule): { w: number; h: number } {
  if (rule.customPaperTwip && rule.customPaperTwip.w > 0 && rule.customPaperTwip.h > 0) {
    return { w: rule.customPaperTwip.w, h: rule.customPaperTwip.h };
  }
  return rule.paper === "Letter"
    ? { w: 12240, h: 15840 }
    : { w: 11906, h: 16838 };
}

function isDarkHexFill(hex: string): boolean {
  const clean = hex.replace(/[^0-9A-Fa-f]/g, "");
  if (clean.length !== 6) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b < 135;
}

function getTableTargetWidthTwip(rule: FormatRule): number {
  const paper = getEffectivePaperDims(rule);
  const printable =
    paper.w - cmToTwip(rule.marginsCm.left) - cmToTwip(rule.marginsCm.right);
  if (rule.columns === 2) {
    const gap = cmToTwip(rule.columnGapCm ?? 0.64);
    return Math.max(2400, Math.floor((printable - gap) / 2));
  }
  return Math.max(3600, printable);
}

function fitInlineImagesToWidth(p: Element, maxWidthEmu: number): void {
  const inlines = p.getElementsByTagNameNS(WP_NS, "inline");
  for (let i = 0; i < inlines.length; i++) {
    const inline = inlines[i];
    const extent = inline.getElementsByTagNameNS(WP_NS, "extent")[0];
    if (!extent) continue;
    const cx = Number(extent.getAttribute("cx") ?? 0);
    const cy = Number(extent.getAttribute("cy") ?? 0);
    if (!cx || !cy || cx <= maxWidthEmu) continue;

    const ratio = maxWidthEmu / cx;
    const newCx = Math.round(maxWidthEmu);
    const newCy = Math.max(1000, Math.round(cy * ratio));
    extent.setAttribute("cx", String(newCx));
    extent.setAttribute("cy", String(newCy));

    const aExts = inline.getElementsByTagNameNS(A_NS, "ext");
    for (let j = 0; j < aExts.length; j++) {
      const aCx = Number(aExts[j].getAttribute("cx") ?? 0);
      const aCy = Number(aExts[j].getAttribute("cy") ?? 0);
      if (Math.abs(aCx - cx) <= 2000 && aCy > 0) {
        aExts[j].setAttribute("cx", String(newCx));
        aExts[j].setAttribute("cy", String(newCy));
      }
    }
  }
}

function getRowCellTexts(tr: Element): string[] {
  return findDirectChildren(tr, "tc").map((tc) =>
    findDirectChildren(tc, "p")
      .map((p) => getParagraphText(p))
      .join(" ")
      .trim()
  );
}

function isKeyValueFormTable(rows: Element[]): boolean {
  if (rows.length < 2) return false;
  const firstCells = findDirectChildren(rows[0], "tc");
  if (firstCells.length !== 2) return false;

  const r0Texts = getRowCellTexts(rows[0]);
  const c0 = r0Texts[0] ?? "";
  if (c0 === "") return true;
  if (TABLE_HEADER_KEYWORDS_RE.test(c0)) return false;

  let c0Sum = 0;
  let c1Sum = 0;
  const sampleCount = Math.min(rows.length, 6);
  for (let i = 0; i < sampleCount; i++) {
    const cells = getRowCellTexts(rows[i]);
    if (cells.length !== 2) return false;
    if (i > 0 && /^\d+\.?$/.test(cells[0])) return false;
    if (cells[0].length > 48) return false;
    c0Sum += cells[0].length;
    c1Sum += cells[1].length;
  }

  const avgC0 = c0Sum / sampleCount;
  const avgC1 = c1Sum / sampleCount;
  return avgC0 <= 38 && avgC1 >= 22 && avgC1 > avgC0;
}

function isTableHeaderRow(rows: Element[]): boolean {
  if (rows.length < 2) return false;
  if (isKeyValueFormTable(rows)) return false;

  const firstRow = rows[0];
  const trPr = findDirectChild(firstRow, "trPr");
  if (trPr && findDirectChild(trPr, "tblHeader")) return true;

  const cellTexts = getRowCellTexts(firstRow);
  if (cellTexts.length === 0) return false;
  const avgLen =
    cellTexts.reduce((acc, s) => acc + s.length, 0) / cellTexts.length;
  return avgLen <= 40 || TABLE_HEADER_KEYWORDS_RE.test(cellTexts[0] ?? "");
}

function getGridColWidths(tbl: Element): number[] {
  const tblGrid = findDirectChild(tbl, "tblGrid");
  if (!tblGrid) return [];
  return findDirectChildren(tblGrid, "gridCol").map((gc) =>
    Number(getWAttr(gc, "w") ?? 0)
  );
}

const CELL_BULLET_START_RE = /^([•●○▪▫]\s*\S|[-–—*]\s+\S)/;

function estimateTextWidthDxa(
  text: string,
  fontPt: number,
  isBold = false
): number {
  const emDxa = fontPt * 20;
  let units = 0;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === " " || ch === "\t") units += 0.28;
    else if (ch >= "A" && ch <= "Z") {
      units += ch === "M" || ch === "W" ? 0.88 : ch === "I" ? 0.36 : 0.67;
    } else if (ch >= "0" && ch <= "9") {
      units += 0.51;
    } else if (ch === "_") {
      units += 0.52;
    } else if ("il.,:;!'|".includes(ch)) {
      units += 0.28;
    } else if (ch === "m" || ch === "w") {
      units += 0.76;
    } else {
      units += 0.48;
    }
  }
  return Math.round(units * emDxa * (isBold ? 1.05 : 1));
}

function getMaxSegmentWidthDxa(
  text: string,
  fontPt: number,
  isBold = false
): number {
  const segs = text.split(/[\s/-]+/).filter(Boolean);
  let maxW = 0;
  for (const s of segs) {
    const w = estimateTextWidthDxa(s, fontPt, isBold);
    if (w > maxW) maxW = w;
  }
  return maxW;
}

function syncTblGridAndRowWidths(
  doc: Document,
  tbl: Element,
  rows: Element[],
  colWidths: number[]
): void {
  if (colWidths.length === 0 || rows.length === 0) return;
  let tblGrid = findDirectChild(tbl, "tblGrid");
  if (!tblGrid) {
    tblGrid = doc.createElementNS(W_NS, "w:tblGrid");
    tbl.insertBefore(tblGrid, rows[0]);
  }
  removeDirectChildren(tblGrid, "gridCol");
  for (const w of colWidths) {
    const gc = doc.createElementNS(W_NS, "w:gridCol");
    setWAttr(gc, "w", String(w));
    tblGrid.appendChild(gc);
  }
}

function clearNonNormalTableCellStyle(pPr: Element): void {
  clearHeadingStyle(pPr);
  const pStyle = findDirectChild(pPr, "pStyle");
  if (pStyle) {
    const val = (getWAttr(pStyle, "val") ?? "").toLowerCase();
    if (val && val !== "normal") {
      pPr.removeChild(pStyle);
    }
  }
}

function healTableCellParagraphs(
  doc: Document,
  tc: Element,
  isHeader: boolean
): void {
  const rawPs = findDirectChildren(tc, "p");
  if (rawPs.length > 1) {
    for (const cp of rawPs) {
      if (!getParagraphText(cp) && !hasParagraphDrawing(cp)) {
        tc.removeChild(cp);
      }
    }
  }

  const ps = findDirectChildren(tc, "p");
  if (ps.length <= 1) return;

  const toRemove: Element[] = [];
  let active = ps[0];

  for (let i = 1; i < ps.length; i++) {
    const cur = ps[i];
    const activePr = findDirectChild(active, "pPr");
    const curPr = findDirectChild(cur, "pPr");
    const hasList =
      (activePr && findDirectChild(activePr, "numPr") !== null) ||
      (curPr && findDirectChild(curPr, "numPr") !== null);
    if (hasList || hasParagraphDrawing(active) || hasParagraphDrawing(cur)) {
      active = cur;
      continue;
    }

    const txtA = getParagraphText(active);
    const txtB = getParagraphText(cur);
    if (!txtA || !txtB) {
      active = cur;
      continue;
    }

    const startsNewItem =
      /^(UC-\d+\b|\d{1,2}[.)]\s+|[a-zA-Z][.)]\s+|[•●○▪▫\-*]\s*|[A-Za-z][A-Za-z0-9 /()-]{1,35}:)/.test(
        txtB
      );
    const shouldMerge =
      isHeader ||
      (!startsNewItem &&
        !/[.!?;:]$/.test(txtA) &&
        (!/\)$/.test(txtA) || /^[a-z(,–-]/.test(txtB) || txtB.length <= 24));

    if (shouldMerge) {
      mergeParagraphInto(active, cur, doc);
      toRemove.push(cur);
    } else {
      active = cur;
    }
  }

  for (const r of toRemove) {
    if (r.parentNode === tc) tc.removeChild(r);
  }
}

function scaleWeightsToTotal(
  weights: number[],
  targetTotal: number,
  mins?: number[]
): number[] {
  const safeCount = Math.max(1, weights.length);
  const floor =
    mins ?? weights.map(() => Math.min(540, Math.floor(targetTotal / safeCount)));
  const minSum = floor.reduce((a, b) => a + b, 0);
  if (minSum >= targetTotal) {
    const fSum = floor.reduce((a, b) => a + b, 0) || 1;
    const out = floor.map((v) =>
      Math.max(360, Math.round((v / fSum) * targetTotal))
    );
    out[out.length - 1] += targetTotal - out.reduce((a, b) => a + b, 0);
    return out;
  }

  const locked = new Array<boolean>(safeCount).fill(false);
  const out = new Array<number>(safeCount).fill(0);
  let remaining = targetTotal;

  while (true) {
    let openWeightSum = 0;
    for (let i = 0; i < safeCount; i++) {
      if (!locked[i]) openWeightSum += Math.max(1, weights[i]);
    }
    if (openWeightSum <= 0) break;

    let worstIdx = -1;
    let worstRatio = 1;
    for (let i = 0; i < safeCount; i++) {
      if (locked[i]) continue;
      const prop = (Math.max(1, weights[i]) / openWeightSum) * remaining;
      if (prop < floor[i]) {
        const ratio = prop / Math.max(1, floor[i]);
        if (ratio < worstRatio) {
          worstRatio = ratio;
          worstIdx = i;
        }
      }
    }

    if (worstIdx !== -1) {
      out[worstIdx] = floor[worstIdx];
      remaining -= floor[worstIdx];
      locked[worstIdx] = true;
      continue;
    }

    let lastOpen = -1;
    for (let i = 0; i < safeCount; i++) {
      if (!locked[i]) {
        out[i] = Math.round(
          (Math.max(1, weights[i]) / openWeightSum) * remaining
        );
        lastOpen = i;
      }
    }
    const diff = targetTotal - out.reduce((a, b) => a + b, 0);
    if (lastOpen >= 0) out[lastOpen] += diff;
    else out[out.length - 1] += diff;
    break;
  }

  return out;
}

function computeOptimalColWidthsDxa(
  tbl: Element,
  rows: Element[],
  colCount: number,
  targetColW: number,
  isKeyValue: boolean,
  hasHeader: boolean,
  tableFontPt: number,
  hPadTotal: number
): number[] {
  const safeCount = Math.max(1, colCount);

  // Kumpulkan panjang teks & token tak terputus per kolom dari isi tabel (sesudah penggabungan baris terpotong)
  const hdrLens = new Array<number>(safeCount).fill(0);
  const maxLens = new Array<number>(safeCount).fill(0);
  const sumLens = new Array<number>(safeCount).fill(0);
  const rowCounts = new Array<number>(safeCount).fill(0);
  const nonEmptyCols = new Array<number>(safeCount).fill(0);
  const maxSegDxa = new Array<number>(safeCount).fill(0);
  const maxHdrSegDxa = new Array<number>(safeCount).fill(0);

  rows.forEach((tr, rIdx) => {
    const cells = findDirectChildren(tr, "tc");
    if (cells.length !== safeCount) return;
    const isHdr = rIdx === 0 && hasHeader;
    cells.forEach((tc, cIdx) => {
      const ps = findDirectChildren(tc, "p");
      let len = 0;
      let hasMedia = false;
      for (const p of ps) {
        const txt = getParagraphText(p);
        len += txt.length;
        if (hasParagraphDrawing(p)) hasMedia = true;
        const segW = getMaxSegmentWidthDxa(txt, tableFontPt, isHdr);
        if (segW > maxSegDxa[cIdx]) maxSegDxa[cIdx] = segW;
        if (isHdr && segW > maxHdrSegDxa[cIdx]) maxHdrSegDxa[cIdx] = segW;
      }
      if (len > 0 || hasMedia) nonEmptyCols[cIdx]++;
      if (isHdr) {
        hdrLens[cIdx] = len;
      } else {
        maxLens[cIdx] = Math.max(maxLens[cIdx], len);
        sumLens[cIdx] += len;
        rowCounts[cIdx]++;
      }
    });
  });

  const avgLens = sumLens.map((s, idx) =>
    rowCounts[idx] > 0 ? s / rowCounts[idx] : hdrLens[idx]
  );

  // Cek lebar grid existing (atau sel baris pertama)
  let rawWidths = getGridColWidths(tbl);
  if (rawWidths.length !== safeCount || rawWidths.some((w) => w <= 0)) {
    const firstCells = findDirectChildren(rows[0], "tc");
    if (firstCells.length === safeCount) {
      rawWidths = firstCells.map((tc) => {
        const tcPr = findDirectChild(tc, "tcPr");
        const tcW = tcPr ? findDirectChild(tcPr, "tcW") : null;
        return tcW && getWAttr(tcW, "type") === "dxa"
          ? Number(getWAttr(tcW, "w") ?? 0)
          : 0;
      });
    }
  }

  const hasValidExisting =
    rawWidths.length === safeCount && rawWidths.every((v) => v > 0);

  if (isKeyValue && safeCount === 2) {
    const existingRatio = hasValidExisting
      ? rawWidths[0] / (rawWidths[0] + rawWidths[1])
      : 0.28;
    const clampedRatio = Math.min(0.34, Math.max(0.24, existingRatio));
    const c0 = Math.round(targetColW * clampedRatio);
    return [c0, targetColW - c0];
  }

  const tokCap = Math.floor(
    targetColW * (safeCount >= 8 ? 0.24 : safeCount >= 5 ? 0.225 : 0.34)
  );
  const tokenMins = new Array<number>(safeCount);
  for (let c = 0; c < safeCount; c++) {
    if (nonEmptyCols[c] === 0) {
      tokenMins[c] = Math.min(260, Math.floor(targetColW * 0.04));
      continue;
    }
    const shortDataBoost =
      maxLens[c] <= 12
        ? Math.max(maxSegDxa[c], estimateTextWidthDxa("0".repeat(maxLens[c]), tableFontPt))
        : 0;
    const reqInner = Math.max(
      maxHdrSegDxa[c],
      Math.min(tokCap - hPadTotal - 30, Math.max(maxSegDxa[c], shortDataBoost))
    );
    const minBase = safeCount >= 8 ? 420 : Math.min(520, Math.floor(targetColW / safeCount));
    tokenMins[c] = Math.max(
      minBase,
      Math.min(tokCap, Math.round(reqInner + hPadTotal + 30))
    );
  }

  const isEqualSplitGrid =
    hasValidExisting &&
    safeCount >= 3 &&
    Math.max(...rawWidths) - Math.min(...rawWidths) <=
      Math.max(80, 0.04 * rawWidths.reduce((a, b) => a + b, 0));

  const maxData = Math.max(...maxLens, 1);
  const minData = Math.min(...maxLens);
  const needsContentRebalance =
    (!hasValidExisting || isEqualSplitGrid || nonEmptyCols.some((cnt) => cnt === 0)) &&
    (maxData / Math.max(1, minData) >= 2.2 ||
      (Math.min(...hdrLens) <= 8 && maxData >= 45) ||
      nonEmptyCols.some((cnt) => cnt === 0));

  if (needsContentRebalance || !hasValidExisting) {
    const weights = new Array<number>(safeCount);
    for (let c = 0; c < safeCount; c++) {
      if (nonEmptyCols[c] === 0) {
        weights[c] = 1;
        continue;
      }
      weights[c] =
        hdrLens[c] * 0.95 +
        Math.min(72, avgLens[c]) * 1.15 +
        Math.sqrt(maxLens[c]) * 2.2 +
        tokenMins[c] / 160;
    }
    return scaleWeightsToTotal(weights, targetColW, tokenMins);
  }

  return scaleWeightsToTotal(rawWidths, targetColW, tokenMins);
}

function normalizeCoverTable(
  doc: Document,
  tbl: Element,
  rule: FormatRule,
  preserveLayoutStyle = false
): void {
  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const hPad = 60;
  const hPadTotal = hPad * 2;
  const printable = getTableTargetWidthTwip(rule);

  const rows = findDirectChildren(tbl, "tr");
  if (rows.length === 0) return;

  const colCount = rows.reduce((max, tr) => {
    const rowCols = findDirectChildren(tr, "tc").reduce((acc, tc) => {
      const tcPr = findDirectChild(tc, "tcPr");
      const gs = Number(
        getWAttr(tcPr ? findDirectChild(tcPr, "gridSpan") : null, "val") ?? 1
      );
      return acc + gs;
    }, 0);
    return Math.max(max, rowCols);
  }, 0);

  const existingGcols = getGridColWidths(tbl);
  const maxLineW = new Array<number>(colCount).fill(0);
  const maxTokW = new Array<number>(colCount).fill(0);

  for (const tr of rows) {
    const cells = findDirectChildren(tr, "tc");
    if (cells.length !== colCount) continue;
    cells.forEach((tc, cIdx) => {
      for (const p of findDirectChildren(tc, "p")) {
        const txt = getParagraphText(p);
        const lineW = estimateTextWidthDxa(txt, rule.fontSizePt, false);
        const tokW = getMaxSegmentWidthDxa(txt, rule.fontSizePt, false);
        if (lineW > maxLineW[cIdx]) maxLineW[cIdx] = lineW;
        if (tokW > maxTokW[cIdx]) maxTokW[cIdx] = tokW;
      }
    });
  }

  const desiredCols = new Array<number>(colCount);
  const minCoverCols = new Array<number>(colCount);
  for (let c = 0; c < colCount; c++) {
    const baseExisting =
      existingGcols.length === colCount && existingGcols[c] > 0
        ? existingGcols[c]
        : 0;
    const minNeed = Math.max(480, maxTokW[c] + hPadTotal + 120);
    const comfortableNeed = Math.min(
      Math.floor(printable * 0.56),
      Math.max(minNeed, maxLineW[c] + hPadTotal + 160)
    );
    minCoverCols[c] = Math.min(Math.floor(printable / Math.max(1, colCount)), minNeed);
    desiredCols[c] = Math.max(baseExisting, comfortableNeed);
  }

  const desiredSum = desiredCols.reduce((a, b) => a + b, 0);
  const coverWidths =
    desiredSum > printable
      ? scaleWeightsToTotal(desiredCols, printable, minCoverCols)
      : desiredCols;
  const finalTblW = coverWidths.reduce((a, b) => a + b, 0);

  const tblPr = getOrCreateOrderedChild(doc, tbl, "tblPr", TBLPR_SEQUENCE);
  removeDirectChildren(tblPr, "tblStyle");
  removeDirectChildren(tblPr, "tblInd");
  removeDirectChildren(tblPr, "tblLook");

  const tblW = getOrCreateOrderedChild(doc, tblPr, "tblW", TBLPR_SEQUENCE);
  setWAttr(tblW, "w", String(finalTblW));
  setWAttr(tblW, "type", "dxa");

  const jcTbl = getOrCreateOrderedChild(doc, tblPr, "jc", TBLPR_SEQUENCE);
  setWAttr(jcTbl, "val", "center");

  // Tabel cover (daftar anggota kelompok / meta sampul) bebas border agar tampil bersih
  removeDirectChildren(tblPr, "tblBorders");
  const borders = getOrCreateOrderedChild(doc, tblPr, "tblBorders", TBLPR_SEQUENCE);
  for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    const b = doc.createElementNS(W_NS, `w:${side}`);
    setWAttr(b, "val", "none");
    setWAttr(b, "sz", "0");
    setWAttr(b, "space", "0");
    setWAttr(b, "color", "auto");
    borders.appendChild(b);
  }

  removeDirectChildren(tblPr, "tblLayout");
  const layout = getOrCreateOrderedChild(doc, tblPr, "tblLayout", TBLPR_SEQUENCE);
  setWAttr(layout, "type", "fixed");

  removeDirectChildren(tblPr, "tblCellMar");
  const tblCellMar = getOrCreateOrderedChild(doc, tblPr, "tblCellMar", TBLPR_SEQUENCE);
  for (const [side, val] of [
    ["top", "40"],
    ["left", String(hPad)],
    ["bottom", "40"],
    ["right", String(hPad)],
  ]) {
    const m = doc.createElementNS(W_NS, `w:${side}`);
    setWAttr(m, "w", val);
    setWAttr(m, "type", "dxa");
    tblCellMar.appendChild(m);
  }
  sortChildrenBySequence(tblPr, TBLPR_SEQUENCE);

  syncTblGridAndRowWidths(doc, tbl, rows, coverWidths);

  for (const tr of rows) {
    removeDirectChildren(tr, "tblPrEx");
    const trPr = findDirectChild(tr, "trPr");
    if (trPr) {
      removeDirectChildren(trPr, "tblHeader");
      removeDirectChildren(trPr, "trHeight");
      getOrCreateOrderedChild(doc, trPr, "cantSplit", TRPR_SEQUENCE);
      sortChildrenBySequence(trPr, TRPR_SEQUENCE);
    }
    const cells = findDirectChildren(tr, "tc");
    let colCursor = 0;
    for (const tc of cells) {
      const tcPr = getOrCreateFirstChild(doc, tc, "tcPr");
      const gridSpan = Math.max(
        1,
        Number(getWAttr(findDirectChild(tcPr, "gridSpan"), "val") ?? 1)
      );
      let spanWidth = 0;
      for (let g = 0; g < gridSpan; g++) {
        spanWidth += coverWidths[colCursor + g] ?? Math.floor(finalTblW / Math.max(1, colCount));
      }
      colCursor += gridSpan;
      const tcW = getOrCreateOrderedChild(doc, tcPr, "tcW", TCPR_SEQUENCE);
      setWAttr(tcW, "w", String(spanWidth));
      setWAttr(tcW, "type", "dxa");

      removeDirectChildren(tcPr, "tcBorders");
      removeDirectChildren(tcPr, "tcMar");
      removeDirectChildren(tcPr, "shd");
      const shd = getOrCreateOrderedChild(doc, tcPr, "shd", TCPR_SEQUENCE);
      setWAttr(shd, "val", "clear");
      setWAttr(shd, "color", "auto");
      setWAttr(shd, "fill", "auto");
      const vAlign = getOrCreateOrderedChild(doc, tcPr, "vAlign", TCPR_SEQUENCE);
      setWAttr(vAlign, "val", "top");
      sortChildrenBySequence(tcPr, TCPR_SEQUENCE);

      for (const cp of findDirectChildren(tc, "p")) {
        cleanSpacesInParagraph(cp);
        const pPr = getOrCreateFirstChild(doc, cp, "pPr");
        clearNonNormalTableCellStyle(pPr);
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
        removeDirectChildren(pPr, "tabs");
        setSpacing(doc, pPr, 240, 20, 20);
        const txt = getParagraphText(cp);
        const existingJc = getWAttr(findDirectChild(pPr, "jc"), "val");
        const isCenteredCoverCell = /^\d{1,2}\.?$/.test(txt) || txt === ":";
        setAlignment(
          doc,
          pPr,
          preserveLayoutStyle && existingJc ? existingJc : isCenteredCoverCell ? "center" : "left"
        );
        applyRunFormatting(doc, cp, {
          font,
          sizeHalfPt: bodyHalfPt,
          color: "000000",
          bold: preserveLayoutStyle ? undefined : false,
          italic: preserveLayoutStyle ? undefined : false,
          caps: false,
        });
      }
    }
  }
}

function normalizeTable(
  doc: Document,
  tbl: Element,
  rule: FormatRule,
  sectionPrintableTwip?: number
): void {
  const font = rule.fontFamily;
  const isTwoColumn = rule.columns === 2;
  const targetColW = sectionPrintableTwip ?? getTableTargetWidthTwip(rule);

  let rows = findDirectChildren(tbl, "tr");
  if (rows.length === 0) return;

  const isKeyValue = isKeyValueFormTable(rows);
  const hasHeader = !isKeyValue && isTableHeaderRow(rows);

  // Hapus baris header duplikat di tengah tabel (sisa pecah halaman konversi PDF)
  if (hasHeader && rows.length >= 3) {
    const r0Norm = getRowCellTexts(rows[0]).map((s) =>
      s.replace(/\s+/g, " ").trim().toLowerCase()
    );
    if (r0Norm.length >= 2 && r0Norm.filter(Boolean).length >= 2) {
      for (let r = rows.length - 1; r >= 1; r--) {
        const rcNorm = getRowCellTexts(rows[r]).map((s) =>
          s.replace(/\s+/g, " ").trim().toLowerCase()
        );
        if (
          rcNorm.length === r0Norm.length &&
          rcNorm.every((t, idx) => t === r0Norm[idx])
        ) {
          tbl.removeChild(rows[r]);
        }
      }
      rows = findDirectChildren(tbl, "tr");
    }
  }

  // Gabungkan paragraf yang terpotong ganti baris di dalam sel sebelum menghitung lebar optimal kolom
  rows.forEach((tr, rIdx) => {
    const isHeader = hasHeader && rIdx === 0;
    for (const tc of findDirectChildren(tr, "tc")) {
      healTableCellParagraphs(doc, tc, isHeader);
    }
  });

  const maxGridCols = rows.reduce((max, tr) => {
    const rowCols = findDirectChildren(tr, "tc").reduce((acc, tc) => {
      const tcPr = findDirectChild(tc, "tcPr");
      const gs = Number(getWAttr(tcPr ? findDirectChild(tcPr, "gridSpan") : null, "val") ?? 1);
      return acc + gs;
    }, 0);
    return Math.max(max, rowCols);
  }, 0);

  const baseTablePt =
    rule.table?.fontSizePt ?? (isTwoColumn ? 8 : Math.max(9, Math.min(10, rule.fontSizePt - 1)));
  const tableFontPt =
    !isTwoColumn && maxGridCols >= 8
      ? Math.min(baseTablePt, 8)
      : !isTwoColumn && maxGridCols >= 5
      ? Math.min(baseTablePt, 9)
      : baseTablePt;
  const hPad = maxGridCols >= 8 ? 45 : maxGridCols >= 5 ? 85 : 110;
  const dxaWidths = computeOptimalColWidthsDxa(
    tbl,
    rows,
    maxGridCols,
    targetColW,
    isKeyValue,
    hasHeader,
    tableFontPt,
    hPad * 2
  );

  // Tentukan kolom mana yang berisi seluruhnya data pendek / kode (<= 6 char atau NIM) untuk diratakan tengah
  const colAllShortCentered = new Array<boolean>(maxGridCols).fill(!isKeyValue && maxGridCols >= 3);
  if (!isKeyValue && maxGridCols >= 3) {
    rows.forEach((tr, rIdx) => {
      if (hasHeader && rIdx === 0) return;
      const cells = findDirectChildren(tr, "tc");
      if (cells.length !== maxGridCols) {
        colAllShortCentered.fill(false);
        return;
      }
      cells.forEach((tc, cIdx) => {
        if (!colAllShortCentered[cIdx]) return;
        const ps = findDirectChildren(tc, "p");
        const txt = ps.map((p) => getParagraphText(p)).join(" ").trim();
        const isShortCentered =
          ps.length <= 1 &&
          ((txt.length <= 6 && /^(\d+\.?|[A-Z]{1,3}-?\d{1,3}|[xX✓✔✗×\-—*]+|Dalam|Luar|Ya|Tidak|OK|PASS|FAIL|)$/i.test(txt)) ||
            /^\d{6,14}$/.test(txt));
        if (!isShortCentered) {
          colAllShortCentered[cIdx] = false;
        }
      });
    });
  }

  // Konfigurasi <w:tblPr> yang seragam, terpusat, tanpa tblInd nyasar
  const tblPr = getOrCreateOrderedChild(doc, tbl, "tblPr", TBLPR_SEQUENCE);
  removeDirectChildren(tblPr, "tblInd");

  const tblW = getOrCreateOrderedChild(doc, tblPr, "tblW", TBLPR_SEQUENCE);
  setWAttr(tblW, "w", String(targetColW));
  setWAttr(tblW, "type", "dxa");

  const jcTbl = getOrCreateOrderedChild(doc, tblPr, "jc", TBLPR_SEQUENCE);
  setWAttr(jcTbl, "val", "center");

  removeDirectChildren(tblPr, "tblBorders");
  const borders = getOrCreateOrderedChild(doc, tblPr, "tblBorders", TBLPR_SEQUENCE);
  for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    const b = doc.createElementNS(W_NS, `w:${side}`);
    setWAttr(b, "val", "single");
    setWAttr(b, "sz", "4");
    setWAttr(b, "space", "0");
    setWAttr(b, "color", "999999");
    borders.appendChild(b);
  }

  removeDirectChildren(tblPr, "tblLayout");
  const layout = getOrCreateOrderedChild(doc, tblPr, "tblLayout", TBLPR_SEQUENCE);
  setWAttr(layout, "type", "fixed");

  removeDirectChildren(tblPr, "tblCellMar");
  const tblCellMar = getOrCreateOrderedChild(doc, tblPr, "tblCellMar", TBLPR_SEQUENCE);
  for (const [side, val] of [
    ["top", "80"],
    ["left", String(hPad)],
    ["bottom", "80"],
    ["right", String(hPad)],
  ]) {
    const m = doc.createElementNS(W_NS, `w:${side}`);
    setWAttr(m, "w", val);
    setWAttr(m, "type", "dxa");
    tblCellMar.appendChild(m);
  }
  sortChildrenBySequence(tblPr, TBLPR_SEQUENCE);

  // Perbarui <w:tblGrid> sesuai lebar dxaWidths final
  syncTblGridAndRowWidths(doc, tbl, rows, dxaWidths);

  const cellFontHalfPt = Math.round(tableFontPt * 2);
  const headerFill = rule.table?.headerFill ?? "EAEAEA";

  const isCompactTable =
    maxGridCols >= 8 ||
    rows.every((tr) =>
      findDirectChildren(tr, "tc").every(
        (tc) => getParagraphText(findDirectChild(tc, "p") ?? tc).length <= 28
      )
    );

  rows.forEach((tr, rIdx) => {
    removeDirectChildren(tr, "tblPrEx");
    const isHeader = hasHeader && rIdx === 0;
    const cells = findDirectChildren(tr, "tc");

    const rowTotalChars = cells.reduce(
      (sum, tc) =>
        sum +
        findDirectChildren(tc, "p")
          .map((p) => getParagraphText(p).length)
          .reduce((a, b) => a + b, 0),
      0
    );

    const trPr = getOrCreateOrderedChild(doc, tr, "trPr", ROW_SEQUENCE);
    removeDirectChildren(trPr, "trHeight");
    if (rowTotalChars <= 650) {
      getOrCreateOrderedChild(doc, trPr, "cantSplit", TRPR_SEQUENCE);
    } else {
      removeDirectChildren(trPr, "cantSplit");
    }
    if (isHeader) {
      getOrCreateOrderedChild(doc, trPr, "tblHeader", TRPR_SEQUENCE);
    } else {
      removeDirectChildren(trPr, "tblHeader");
    }
    sortChildrenBySequence(trPr, TRPR_SEQUENCE);

    let colCursor = 0;

    for (let cIdx = 0; cIdx < cells.length; cIdx++) {
      const tc = cells[cIdx];
      const tcPr = getOrCreateFirstChild(doc, tc, "tcPr");
      const gridSpan = Math.max(
        1,
        Number(getWAttr(findDirectChild(tcPr, "gridSpan"), "val") ?? 1)
      );

      let spanWidth = 0;
      for (let g = 0; g < gridSpan; g++) {
        spanWidth += dxaWidths[colCursor + g] ?? Math.floor(targetColW / Math.max(1, maxGridCols));
      }
      const tcW = getOrCreateOrderedChild(doc, tcPr, "tcW", TCPR_SEQUENCE);
      setWAttr(tcW, "w", String(spanWidth));
      setWAttr(tcW, "type", "dxa");

      const effectiveColIdx = colCursor;
      colCursor += gridSpan;

      const isKeyLabelCell = isKeyValue && cIdx === 0;
      removeDirectChildren(tcPr, "tcBorders");
      removeDirectChildren(tcPr, "shd");
      const shd = getOrCreateOrderedChild(doc, tcPr, "shd", TCPR_SEQUENCE);
      setWAttr(shd, "val", "clear");
      setWAttr(shd, "color", "auto");
      setWAttr(
        shd,
        "fill",
        isHeader ? headerFill : isKeyLabelCell ? "F3F4F6" : "auto"
      );

      removeDirectChildren(tcPr, "tcMar");

      const vAlign = getOrCreateOrderedChild(doc, tcPr, "vAlign", TCPR_SEQUENCE);
      setWAttr(vAlign, "val", isHeader || isCompactTable ? "center" : "top");
      sortChildrenBySequence(tcPr, TCPR_SEQUENCE);

      const cellPs = findDirectChildren(tc, "p");
      for (const cp of cellPs) {
        cleanSpacesInParagraph(cp);
        const txt = getParagraphText(cp);
        if (!txt && hasParagraphDrawing(cp)) {
          const pPr = getOrCreateFirstChild(doc, cp, "pPr");
          setAlignment(doc, pPr, "center");
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
          continue;
        }
        const pPr = getOrCreateFirstChild(doc, cp, "pPr");
        const hasNumPr = findDirectChild(pPr, "numPr") !== null;
        if (!hasNumPr) {
          clearNonNormalTableCellStyle(pPr);
        } else {
          clearHeadingStyle(pPr);
        }
        removeDirectChildren(pPr, "tabs");
        const isCellList =
          !isHeader &&
          (hasNumPr ||
            CELL_BULLET_START_RE.test(txt) ||
            (cellPs.length >= 2 && isManualListText(txt)));
        setSpacing(doc, pPr, 240, 20, 20);
        if (isCellList) {
          setIndent(doc, pPr, { left: 260, hanging: 240 });
        } else {
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
        }

        const isShortCodeOrMark =
          !isKeyValue &&
          ((gridSpan === 1 && colAllShortCentered[effectiveColIdx]) ||
            (txt.length <= 4 && /^\d+\.?$/.test(txt)));
        const targetCellJc = isHeader || isShortCodeOrMark ? "center" : "left";
        setAlignment(doc, pPr, targetCellJc);

        applyRunFormatting(doc, cp, {
          font,
          sizeHalfPt: cellFontHalfPt,
          color:
            isHeader && isDarkHexFill(headerFill)
              ? "FFFFFF"
              : "000000",
          bold:
            isHeader || isKeyLabelCell
              ? true
              : isKeyValue && rIdx === 0 && cIdx === 1
              ? false
              : undefined,
          italic: isHeader ? false : undefined,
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
  const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
  const h1Color = rule.headings.h1Color ?? "000000";

  // 1. Bersihkan docDefaults dari font/warna tema bawaan Word
  const docDefaults = stylesDoc.getElementsByTagNameNS(W_NS, "docDefaults")[0];
  if (docDefaults) {
    const rPrDef = findDirectChild(docDefaults, "rPrDefault");
    const defRPr = rPrDef ? findDirectChild(rPrDef, "rPr") : null;
    if (defRPr) {
      const rFonts = getOrCreateOrderedChild(
        stylesDoc,
        defRPr,
        "rFonts",
        RPR_SEQUENCE
      );
      clearThemeFontAttrs(rFonts);
      setWAttr(rFonts, "ascii", font);
      setWAttr(rFonts, "hAnsi", font);
      setWAttr(rFonts, "cs", font);
      setWAttr(rFonts, "eastAsia", font);

      const sz = getOrCreateOrderedChild(stylesDoc, defRPr, "sz", RPR_SEQUENCE);
      setWAttr(sz, "val", String(bodyHalfPt));
      const szCs = getOrCreateOrderedChild(stylesDoc, defRPr, "szCs", RPR_SEQUENCE);
      setWAttr(szCs, "val", String(bodyHalfPt));
    }
  }

  // 2. Pastikan style Normal, Heading1..Heading4, dan Caption ada dan tersinkron sesuai urutan CT_Style
  const stylesRoot = stylesDoc.getElementsByTagNameNS(W_NS, "styles")[0];
  const existingIds = new Set<string>();
  const existingStyles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
  for (let i = 0; i < existingStyles.length; i++) {
    const sid = getWAttr(existingStyles[i], "styleId");
    if (sid) existingIds.add(sid);
  }
  if (stylesRoot) {
    for (const reqId of ["Normal", "Heading1", "Heading2", "Heading3", "Heading4", "Caption"]) {
      if (!existingIds.has(reqId)) {
        const st = stylesDoc.createElementNS(W_NS, "w:style");
        setWAttr(st, "type", "paragraph");
        setWAttr(st, "styleId", reqId);
        const nm = stylesDoc.createElementNS(W_NS, "w:name");
        setWAttr(
          nm,
          "val",
          reqId === "Normal"
            ? "Normal"
            : reqId === "Caption"
            ? "caption"
            : `heading ${reqId.slice(-1)}`
        );
        st.appendChild(nm);
        if (reqId !== "Normal") {
          const bo = stylesDoc.createElementNS(W_NS, "w:basedOn");
          setWAttr(bo, "val", "Normal");
          st.appendChild(bo);
          const nx = stylesDoc.createElementNS(W_NS, "w:next");
          setWAttr(nx, "val", "Normal");
          st.appendChild(nx);
        }
        stylesRoot.appendChild(st);
      }
    }
  }

  const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
  for (let i = 0; i < styles.length; i++) {
    const st = styles[i];
    const styleId = getWAttr(st, "styleId");
    const styleType = getWAttr(st, "type");
    if (styleType === "table") {
      const tblPPr = findDirectChild(st, "pPr");
      if (tblPPr) {
        setIndent(stylesDoc, tblPPr, { left: 0, firstLine: 0 });
        sortChildrenBySequence(tblPPr, PPR_SEQUENCE);
        sortChildrenBySequence(st, STYLE_SEQUENCE);
      }
      continue;
    }
    if (
      styleId !== "Normal" &&
      styleId !== "Heading1" &&
      styleId !== "Heading2" &&
      styleId !== "Heading3" &&
      styleId !== "Heading4" &&
      styleId !== "Caption"
    ) {
      continue;
    }

    // Pastikan pPr SELALU berada sebelum rPr di dalam <w:style> sesuai CT_Style!
    const pPr = getOrCreateOrderedChild(stylesDoc, st, "pPr", STYLE_SEQUENCE);
    const rPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);

    const rFonts = getOrCreateOrderedChild(
      stylesDoc,
      rPr,
      "rFonts",
      RPR_SEQUENCE
    );
    clearThemeFontAttrs(rFonts);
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
    clearThemeColorAttrs(color);
    setWAttr(color, "val", styleId === "Heading1" ? h1Color : "000000");

    const szVal =
      styleId === "Heading1"
        ? h1HalfPt
        : styleId === "Heading2"
        ? h2HalfPt
        : styleId === "Heading3" || styleId === "Heading4"
        ? h3HalfPt
        : styleId === "Caption"
        ? Math.round((rule.caption?.fontSizePt ?? Math.max(8, rule.fontSizePt - 1)) * 2)
        : bodyHalfPt;

    const sz = getOrCreateOrderedChild(stylesDoc, rPr, "sz", RPR_SEQUENCE);
    setWAttr(sz, "val", String(szVal));
    const szCs = getOrCreateOrderedChild(stylesDoc, rPr, "szCs", RPR_SEQUENCE);
    setWAttr(szCs, "val", String(szVal));

    if (styleId === "Normal") {
      setSpacing(stylesDoc, pPr, lineTwip, 0, spaceAfterTwip);
      setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
      setAlignment(stylesDoc, pPr, rule.justifyBody ? "both" : "left");
    } else if (styleId === "Heading1") {
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      if (rule.headings.h1Bold === false) {
        setWAttr(b, "val", "0");
      } else {
        removeWAttr(b, "val");
      }
      const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
      setWAttr(it, "val", "0");
      if (rule.headings.h1Uppercase) {
        const caps = getOrCreateOrderedChild(stylesDoc, rPr, "caps", RPR_SEQUENCE);
        removeWAttr(caps, "val");
      } else {
        removeDirectChildren(rPr, "caps");
      }
      setAlignment(stylesDoc, pPr, rule.headings.h1Center ? "center" : "left");
      setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
      setSpacing(stylesDoc, pPr, lineTwip, 0, rule.spaceAfterPt === 0 ? 0 : 240);
      const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "0");
    } else if (styleId === "Heading2" || styleId === "Heading3" || styleId === "Heading4") {
      const styleHasOutlineHanging =
        getActiveNumPrInfo(pPr) !== null &&
        Number(getWAttr(findDirectChild(pPr, "ind"), "hanging") ?? 0) > 0;
      if (styleId === "Heading2") {
        const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
        removeWAttr(b, "val");
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        setWAttr(it, "val", "0");
        removeDirectChildren(rPr, "caps");
        setAlignment(stylesDoc, pPr, "left");
        if (!styleHasOutlineHanging) {
          setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "1");
      } else if (styleId === "Heading3") {
        const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
        removeWAttr(b, "val");
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        setWAttr(it, "val", "0");
        removeDirectChildren(rPr, "caps");
        setAlignment(stylesDoc, pPr, "left");
        if (!styleHasOutlineHanging) {
          setIndent(stylesDoc, pPr, {
            left: rule.headings.indentSubheadings ? 340 : 0,
            firstLine: 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "2");
      } else {
        const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
        if (rule.headings.indentSubheadings) {
          setWAttr(b, "val", "0");
        } else {
          removeWAttr(b, "val");
        }
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        setWAttr(it, "val", "0");
        removeDirectChildren(rPr, "caps");
        setAlignment(stylesDoc, pPr, "left");
        if (!styleHasOutlineHanging) {
          setIndent(stylesDoc, pPr, {
            left: rule.headings.indentSubheadings ? 680 : 0,
            firstLine: 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "3");
      }
    } else if (styleId === "Caption") {
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      removeWAttr(b, "val");
      setAlignment(stylesDoc, pPr, "center");
      setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
    }
    sortChildrenBySequence(pPr, PPR_SEQUENCE);
    sortChildrenBySequence(rPr, RPR_SEQUENCE);
    sortChildrenBySequence(st, STYLE_SEQUENCE);
  }
}

export function getEffectiveRunProps(
  r: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext,
  pPrRPr: Element | null = null
): { font: string; sizePt: number; color: string; hasThemeMismatch: boolean } {
  const rPr = findDirectChild(r, "rPr");
  const rf = rPr ? findDirectChild(rPr, "rFonts") : null;
  const pRf = pPrRPr ? findDirectChild(pPrRPr, "rFonts") : null;
  const asciiTheme = getWAttr(rf, "asciiTheme") ?? getWAttr(pRf, "asciiTheme");
  const explicitFont =
    getWAttr(rf, "ascii") ??
    getWAttr(rf, "hAnsi") ??
    getWAttr(pRf, "ascii") ??
    getWAttr(pRf, "hAnsi");
  const styleFont = resolveStyleProp(styleCtx, pStyleVal, "font");
  const font = explicitFont ?? styleFont ?? styleCtx.defaultFont;

  const szAttr =
    getWAttr(rPr ? findDirectChild(rPr, "sz") : null, "val") ??
    getWAttr(pPrRPr ? findDirectChild(pPrRPr, "sz") : null, "val");
  const explicitSize = szAttr && Number(szAttr) > 0 ? Number(szAttr) / 2 : undefined;
  const styleSize = resolveStyleProp(styleCtx, pStyleVal, "sizePt");
  const sizePt = explicitSize ?? styleSize ?? styleCtx.defaultSizePt;

  const colEl = rPr ? findDirectChild(rPr, "color") : null;
  const pColEl = pPrRPr ? findDirectChild(pPrRPr, "color") : null;
  const explicitColor = getWAttr(colEl, "val") ?? getWAttr(pColEl, "val");
  const themeColor = getWAttr(colEl, "themeColor") ?? getWAttr(pColEl, "themeColor");
  const styleColor = resolveStyleProp(styleCtx, pStyleVal, "color");
  const color = explicitColor ?? styleColor ?? "000000";

  return {
    font,
    sizePt,
    color,
    hasThemeMismatch: Boolean(asciiTheme || themeColor),
  };
}

export async function auditDocx(
  file: File,
  rule: FormatRule
): Promise<AuditReport> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new Error("Struktur XML pada word/document.xml rusak atau tidak valid.");
  }

  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc);
  const numberingFile = zip.file("word/numbering.xml");
  const numberingDoc = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const bulletNumKeys = parseBulletNumKeys(numberingDoc);

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    throw new Error("Struktur <w:body> tidak ditemukan pada word/document.xml.");
  }

  const issues: AuditIssue[] = [];
  const totalChecks = 9;
  let passedChecks = 0;

  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const lastSect = sectPrs.length > 0 ? sectPrs[sectPrs.length - 1] : null;
  const tol = rule.toleranceCm ?? 0.2;

  // 1. Ukuran Kertas
  const pgSz = lastSect ? findDirectChild(lastSect, "pgSz") : null;
  const rawW = Number(getWAttr(pgSz, "w") ?? 0);
  const rawH = Number(getWAttr(pgSz, "h") ?? 0);
  const isLandscape = getWAttr(pgSz, "orient") === "landscape";
  const actualW = isLandscape && rawW > rawH ? rawH : rawW;
  const actualH = isLandscape && rawW > rawH ? rawW : rawH;

  const expectedPaper = getEffectivePaperDims(rule);
  const detectedPaper =
    actualW > 0
      ? Math.abs(actualW - 11906) <= 120 && Math.abs(actualH - 16838) <= 120
        ? "A4"
        : Math.abs(actualW - 12240) <= 120 && Math.abs(actualH - 15840) <= 120
        ? "Letter"
        : `${twipToCm(actualW)} × ${twipToCm(actualH)} cm`
      : "Tidak terbaca";

  const expectedPaperLabel = rule.customPaperTwip?.label ?? rule.paper;
  if (
    Math.abs(actualW - expectedPaper.w) <= 120 &&
    Math.abs(actualH - expectedPaper.h) <= 120
  ) {
    passedChecks++;
  } else {
    issues.push({
      id: "paper-size",
      category: "paper",
      severity: "error",
      title: `Ukuran kertas bukan ${expectedPaperLabel}`,
      detail: `Terdeteksi ${detectedPaper}, standar preset membutuhkan ${expectedPaperLabel}.`,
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
      ? `Atas ${detectedMarginsCm.top}, Kiri ${detectedMarginsCm.left}, Kanan ${detectedMarginsCm.right}, Bawah ${detectedMarginsCm.bottom} cm`
      : "Tidak terbaca";
    issues.push({
      id: "margins",
      category: "margin",
      severity: "error",
      title: "Margin halaman belum sesuai standar",
      detail: `Saat ini: ${actualStr}. Standar (A-Ki-Ka-B): ${rule.marginsCm.top}-${rule.marginsCm.left}-${rule.marginsCm.right}-${rule.marginsCm.bottom} cm.`,
      autoFixable: true,
    });
  }

  // 3. Jumlah Kolom
  const colsEl = lastSect ? findDirectChild(lastSect, "cols") : null;
  const detectedColumns = Math.max(1, Number(getWAttr(colsEl, "num") ?? 1));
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

  // Klasifikasi seluruh blok dokumen menggunakan classifier yang sama dengan autoFixDocx
  const bodyChildren = getBodyChildren(body);
  const blocks = classifyDocumentBlocks(bodyChildren, rule, styleCtx, bulletNumKeys);

  // 4 & 5. Font Family, Ukuran Font Isi, & Warna Teks
  const fontCounts = new Map<string, number>();
  const bodySizeCounts = new Map<number, number>();
  let nonBlackRuns = 0;
  let themeOverrideRuns = 0;

  const allowedH1Color = (rule.headings.h1Color ?? "000000").toUpperCase();

  for (const blk of blocks) {
    if (
      blk.role === "hidden-anchor" ||
      blk.role === "empty" ||
      blk.role === "protected-empty" ||
      blk.role === "pdf-page-artifact" ||
      blk.role === "code"
    ) {
      continue;
    }

    const inspectParagraphRuns = (p: Element, isH1: boolean, isBodyLike: boolean) => {
      const pPr = findDirectChild(p, "pPr");
      const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
      const pStyle = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? blk.pStyleVal;
      for (const r of getParagraphVisibleRuns(p)) {
        if (!getRunText(r).trim()) continue;
        const eff = getEffectiveRunProps(r, pStyle, styleCtx, pPrRPr);
        fontCounts.set(eff.font, (fontCounts.get(eff.font) ?? 0) + 1);
        if (isBodyLike) {
          bodySizeCounts.set(eff.sizePt, (bodySizeCounts.get(eff.sizePt) ?? 0) + 1);
        }
        if (eff.hasThemeMismatch && eff.font.toLowerCase() !== rule.fontFamily.toLowerCase()) {
          themeOverrideRuns++;
        }
        const upCol = eff.color.toUpperCase();
        const isBlackOrAuto = upCol === "000000" || upCol === "AUTO";
        const isExpectedH1Col = isH1 && upCol === allowedH1Color;
        if (!isBlackOrAuto && !isExpectedH1Col && upCol !== "FFFFFF") {
          nonBlackRuns++;
        }
      }
    };

    if (blk.role === "table" || blk.role === "cover-table" || blk.role === "layout-table") {
      const ps = blk.el.getElementsByTagNameNS(W_NS, "p");
      for (let pi = 0; pi < ps.length; pi++) {
        inspectParagraphRuns(ps[pi], false, false);
      }
    } else if (blk.el.localName === "p") {
      inspectParagraphRuns(
        blk.el,
        blk.role === "h1" || blk.role === "toc-heading" || blk.role === "paper-header",
        blk.role === "body" || blk.role === "list"
      );
    }
  }

  const detectedFonts = [...fontCounts.entries()]
    .sort((a, b) => b[1] - a[1])
    .map(([name]) => name);

  const fontOk =
    detectedFonts.length > 0 &&
    detectedFonts.every((f) => f.toLowerCase() === rule.fontFamily.toLowerCase()) &&
    themeOverrideRuns === 0;

  if (fontOk) {
    passedChecks++;
  } else {
    issues.push({
      id: "font-family",
      category: "font",
      severity: "error",
      title: `Jenis font belum seragam (${rule.fontFamily})`,
      detail: `Ditemukan font: ${detectedFonts.slice(0, 4).join(", ") || "Default"}${
        themeOverrideRuns > 0 ? ` (${themeOverrideRuns} run memakai font tema Word)` : ""
      }.`,
      autoFixable: true,
    });
  }

  const dominantBodySize =
    [...bodySizeCounts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ??
    styleCtx.defaultSizePt;

  if (Math.abs(dominantBodySize - rule.fontSizePt) <= 0.5 && nonBlackRuns === 0) {
    passedChecks++;
  } else {
    issues.push({
      id: "font-size-color",
      category: "font",
      severity: Math.abs(dominantBodySize - rule.fontSizePt) > 0.5 ? "error" : "warning",
      title: "Ukuran font isi atau warna teks belum konsisten",
      detail: `Dominan ${dominantBodySize || "?"}pt (target ${rule.fontSizePt}pt)${
        nonBlackRuns > 0 ? `, terdapat ${nonBlackRuns} bagian teks berwarna/non-standar.` : "."
      }`,
      autoFixable: true,
    });
  }

  // 6, 7, 8, 9. Spasi Baris, Heading Hierarchy, Alignment, & Style Consistency (docx-style-auditor)
  const spCounts = new Map<number, number>();
  const headingCounts = { h1: 0, h2: 0, h3: 0, h4: 0 };
  let headingIssues = 0;
  const headingExamples: string[] = [];
  let badAlignCount = 0;
  const alignExamples: string[] = [];
  let badIndentCount = 0;
  const indentExamples: string[] = [];
  let auditPrevWasHeading = false;

  // Style-consistency tracking (vendor-neutral seperti docx_style_auditor.py)
  let lastHeadingLevel: number | null = null;
  let headingJumps = 0;
  const jumpExamples: string[] = [];
  let directOverrideHeadings = 0;
  const overrideExamples: string[] = [];
  let emptyStreak = 0;
  let excessEmptyParagraphs = 0;
  let nonEmptyCount = 0;

  for (const blk of blocks) {
    if (blk.role === "empty") {
      emptyStreak++;
      if (emptyStreak >= 2) {
        excessEmptyParagraphs++;
      }
      continue;
    }
    if (blk.role !== "protected-empty") {
      emptyStreak = 0;
    }

    if (
      blk.role === "hidden-anchor" ||
      blk.role === "protected-empty" ||
      blk.role === "pdf-page-artifact" ||
      blk.role === "table" ||
      blk.role === "cover-table" ||
      blk.role === "layout-table" ||
      blk.role === "code" ||
      blk.role === "media"
    ) {
      if (blk.role !== "hidden-anchor" && blk.role !== "protected-empty") {
        auditPrevWasHeading = false;
      }
      continue;
    }

    nonEmptyCount++;

    const pPr = findDirectChild(blk.el, "pPr");
    const jcRaw = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val");
    const jcEff = jcRaw || resolveStyleProp(styleCtx, blk.pStyleVal, "jc") || "left";
    const sp = pPr ? findDirectChild(pPr, "spacing") : null;
    const lineVal = Number(getWAttr(sp, "line") ?? 0);
    const effSpacing =
      lineVal > 0
        ? Number((lineVal / 240).toFixed(2))
        : resolveStyleProp(styleCtx, blk.pStyleVal, "lineSpacing") ??
          styleCtx.defaultLineSpacing;

    if (blk.role === "body" || blk.role === "list") {
      spCounts.set(effSpacing, (spCounts.get(effSpacing) ?? 0) + 1);
    }

    if (
      blk.role === "h1" ||
      blk.role === "h2" ||
      blk.role === "h3" ||
      blk.role === "h4" ||
      blk.role === "toc-heading" ||
      blk.role === "abstract-heading"
    ) {
      const hNum =
        blk.role === "h2"
          ? 2
          : blk.role === "h3"
          ? 3
          : blk.role === "h4"
          ? 4
          : 1;

      if (blk.role === "h1" || blk.role === "toc-heading") headingCounts.h1++;
      else if (blk.role === "h2") headingCounts.h2++;
      else if (blk.role === "h3") headingCounts.h3++;
      else if (blk.role === "h4") headingCounts.h4++;

      // Cek lompatan level heading (docx-style-auditor: H1 -> H3)
      if (lastHeadingLevel !== null && hNum - lastHeadingLevel >= 2) {
        headingJumps++;
        if (jumpExamples.length < 3) {
          jumpExamples.push(`H${lastHeadingLevel} → H${hNum}: "${blk.text.slice(0, 45)}"`);
        }
      }
      lastHeadingLevel = hNum;

      // Cek kesesuaian format heading terhadap rule
      const runs = getParagraphVisibleRuns(blk.el).filter(
        (r) => getRunText(r).trim().length > 0
      );
      const firstRunEff = runs[0]
        ? getEffectiveRunProps(runs[0], blk.pStyleVal, styleCtx)
        : null;
      const inheritedBold = resolveStyleProp(styleCtx, blk.pStyleVal, "bold") ?? false;
      const isBold = isParagraphBold(blk.el, inheritedBold);

      let hasHeadingProblem = false;
      if (blk.role === "h1" || blk.role === "toc-heading") {
        const expectedJc = rule.headings.h1Center ? "center" : "left";
        const expectedBold = rule.headings.h1Bold !== false;
        const badCase =
          rule.headings.h1Uppercase === true && blk.text !== blk.text.toUpperCase();
        const badAlign = jcEff !== expectedJc;
        const badSize =
          firstRunEff !== null && Math.abs(firstRunEff.sizePt - rule.headings.h1Pt) > 0.5;
        const badBold = isBold !== expectedBold;
        if (badCase || badAlign || badSize || badBold) {
          hasHeadingProblem = true;
        }
      } else if (blk.role === "h2" || blk.role === "h3" || blk.role === "h4") {
        const targetPt = blk.role === "h2" ? rule.headings.h2Pt : rule.headings.h3Pt;
        const expectedBold =
          blk.role === "h4" && rule.headings.indentSubheadings ? false : true;
        const badAlign = jcEff !== "left";
        const badSize =
          firstRunEff !== null && Math.abs(firstRunEff.sizePt - targetPt) > 0.5;
        const badBold = isBold !== expectedBold;
        const indEl = pPr ? findDirectChild(pPr, "ind") : null;
        const actualLeftTwip = Number(getWAttr(indEl, "left") ?? 0);
        const actualHangingTwip = Number(getWAttr(indEl, "hanging") ?? 0);
        const hasOutlineNum = getActiveNumPrInfo(pPr) !== null;
        const visualLeftTwip =
          hasOutlineNum && actualHangingTwip > 0
            ? Math.max(0, actualLeftTwip - actualHangingTwip)
            : actualLeftTwip;
        const expectedLeftTwip =
          blk.role === "h3" && rule.headings.indentSubheadings
            ? 340
            : blk.role === "h4" && rule.headings.indentSubheadings
            ? 680
            : 0;
        const delegatesIndentToNumbering = hasOutlineNum && !indEl;
        const badIndent =
          !delegatesIndentToNumbering &&
          Math.abs(visualLeftTwip - expectedLeftTwip) > 85;
        if (badAlign || badSize || badBold || badIndent) {
          hasHeadingProblem = true;
        }
      }

      if (hasHeadingProblem) {
        headingIssues++;
        if (headingExamples.length < 3) {
          headingExamples.push(blk.text.slice(0, 50));
        }
      }

      // Cek direct formatting override pada heading yang konflik dengan style/rule (docx-style-auditor)
      if (/^heading/i.test(blk.pStyleVal)) {
        const styleTargetPt =
          hNum === 1
            ? rule.headings.h1Pt
            : hNum === 2
            ? rule.headings.h2Pt
            : rule.headings.h3Pt;
        const hasConflictingDirectSz = runs.some((r) => {
          const rPr = findDirectChild(r, "rPr");
          const szVal = getWAttr(rPr ? findDirectChild(rPr, "sz") : null, "val");
          return szVal && Math.abs(Number(szVal) / 2 - styleTargetPt) > 0.5;
        });
        if (hasConflictingDirectSz) {
          directOverrideHeadings++;
          if (overrideExamples.length < 3) {
            overrideExamples.push(blk.text.slice(0, 45));
          }
        }
      }
      if (blk.role !== "abstract-heading") {
        auditPrevWasHeading = true;
      } else {
        auditPrevWasHeading = false;
      }
      continue;
    }

    // Alignment & indent check untuk paragraf isi ("body") naratif
    if (blk.role === "body") {
      const isFirstAfterHeading = auditPrevWasHeading;
      auditPrevWasHeading = false;
      const spec = getBodyParagraphLayoutSpec(
        blk.text,
        blk.hasSoftBreak,
        isFirstAfterHeading,
        rule
      );
      if (spec.checkAlignmentInAudit && jcEff !== spec.align) {
        badAlignCount++;
        if (alignExamples.length < 3) {
          alignExamples.push(blk.text.slice(0, 45));
        }
      }
      if (spec.checkIndentInAudit) {
        const indEl = pPr ? findDirectChild(pPr, "ind") : null;
        const rawFirstLine = getWAttr(indEl, "firstLine");
        const styleFirstCm = resolveStyleProp(styleCtx, blk.pStyleVal, "firstLineCm");
        const actualFirstLine = rawFirstLine
          ? Number(rawFirstLine)
          : styleFirstCm
            ? cmToTwip(styleFirstCm)
            : 0;
        const hasRawTab = hasLeadingIndentTab(blk.el) && actualFirstLine === 0;
        const targetIndentTwip = spec.useFirstLineIndent
          ? cmToTwip(rule.firstLineIndentCm)
          : 0;
        if (hasRawTab || Math.abs(actualFirstLine - targetIndentTwip) > 160) {
          badIndentCount++;
          if (indentExamples.length < 3) {
            indentExamples.push(blk.text.slice(0, 45));
          }
        }
      }
    } else {
      auditPrevWasHeading = false;
    }
  }

  // Hasil Cek 6: Spasi Baris
  const dominantSpacing =
    [...spCounts.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ??
    styleCtx.defaultLineSpacing;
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

  // Hasil Cek 7: Hierarki & Format Heading
  if (headingIssues === 0) {
    passedChecks++;
  } else {
    const h1Label = rule.headings.h1Center ? "tengah" : "rata kiri";
    const h1Case = rule.headings.h1Uppercase ? "HURUF BESAR + " : "";
    const h1Weight = rule.headings.h1Bold === false ? "regular" : "bold";
    issues.push({
      id: "headings",
      category: "heading",
      severity: "warning",
      title: `${headingIssues} heading belum sesuai aturan preset`,
      detail: `Standar preset: H1 ${h1Case}${h1Weight} + ${h1Label} (${rule.headings.h1Pt}pt); H2 rata kiri (${rule.headings.h2Pt}pt)${
        rule.headings.indentSubheadings
          ? "; H3/H4 menjorok berjenjang."
          : "; H3/H4 rata kiri."
      }`,
      autoFixable: true,
      examples: headingExamples,
    });
  }

  // Hasil Cek 8: Alignment & Indentasi Paragraf Isi
  if (badAlignCount === 0 && badIndentCount === 0) {
    passedChecks++;
  } else {
    const parts: string[] = [];
    if (badAlignCount > 0) {
      parts.push(
        `${badAlignCount} paragraf isi belum rata ${
          rule.justifyBody ? "kiri-kanan (Justify)" : "kiri"
        }`
      );
    }
    if (badIndentCount > 0) {
      parts.push(
        `${badIndentCount} paragraf isi belum sesuai aturan indentasi awal (${rule.firstLineIndentCm} cm${
          rule.noFirstLineIndentAfterHeading ? ", paragraf 1 setelah sub-bab lurus" : ""
        })`
      );
    }
    issues.push({
      id: "alignment",
      category: "alignment",
      severity: "warning",
      title: parts.join(" & "),
      detail:
        "Auto-Fix menyeragamkan perataan dan indentasi paragraf isi tanpa merusak cover, abstrak, caption, maupun daftar isi.",
      autoFixable: true,
      examples: [...alignExamples, ...indentExamples].slice(0, 3),
    });
  }

  // Hasil Cek 9: Style Consistency (docx-style-auditor)
  const consistencyProblemCount =
    headingJumps + directOverrideHeadings + excessEmptyParagraphs;

  if (consistencyProblemCount === 0) {
    passedChecks++;
  } else {
    if (excessEmptyParagraphs > 0) {
      issues.push({
        id: "excess-empty-paragraphs",
        category: "consistency",
        severity: "warning",
        title: `${excessEmptyParagraphs} paragraf kosong berulang terdeteksi`,
        detail:
          "Terdapat baris Enter kosong berulang sebagai pemisah manual. Auto-Fix membersihkannya dengan aman.",
        autoFixable: true,
      });
    }
    if (directOverrideHeadings > 0) {
      issues.push({
        id: "direct-heading-override",
        category: "consistency",
        severity: "warning",
        title: `${directOverrideHeadings} heading memiliki override ukuran font manual`,
        detail:
          "Ukuran font langsung pada teks heading bertentangan dengan standar style preset.",
        autoFixable: true,
        examples: overrideExamples,
      });
    }
    if (headingJumps > 0) {
      issues.push({
        id: "heading-level-jump",
        category: "consistency",
        severity: "warning",
        title: `${headingJumps} lompatan level heading (mis. H1 langsung H3)`,
        detail:
          "Periksa urutan nomor sub-bab agar hierarki heading berurutan (H1 → H2 → H3).",
        autoFixable: false,
        examples: jumpExamples,
      });
    }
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
      styleConsistency: {
        headingJumps,
        directOverrideHeadings,
        excessEmptyParagraphs,
      },
    },
  };
}

function normalizeHeaderFooterXml(xmlDoc: Document, font: string): void {
  const ps = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    applyRunFormatting(xmlDoc, ps[i], { font });
  }
  preserveAllWhitespaceInDoc(xmlDoc);
}

function splitTrailingSubheadingFromBody(
  doc: Document,
  body: Element,
  el: Element
): boolean {
  const runs = getParagraphVisibleRuns(el);
  if (runs.length < 3) return false;

  // Abaikan run trailing kosong di ujung
  let end = runs.length - 1;
  while (end >= 0 && !getRunText(runs[end]).trim()) {
    end--;
  }
  if (end <= 1) return false;

  const isRunBold = (r: Element): boolean => {
    const rPr = findDirectChild(r, "rPr");
    const bEl = rPr ? findDirectChild(rPr, "b") : null;
    if (!bEl) return false;
    const v = getWAttr(bEl, "val");
    return v !== "0" && v !== "false";
  };

  let start = end;
  while (start >= 0 && isRunBold(runs[start])) {
    start--;
  }
  const boldStart = start + 1;
  if (boldStart > end || boldStart <= 0) return false;

  const tailText = runs
    .slice(boldStart, end + 1)
    .map((r) => getRunText(r))
    .join("")
    .trim();
  const prevText = runs
    .slice(0, boldStart)
    .map((r) => getRunText(r))
    .join("")
    .trim();

  if (
    !/^\d+\.\d+\.?\s+[A-Z]\S*/.test(tailText) ||
    tailText.length > 85 ||
    !/[.!?]$/.test(prevText)
  ) {
    return false;
  }

  const newP = doc.createElementNS(W_NS, "w:p");
  for (let i = boldStart; i < runs.length; i++) {
    newP.appendChild(runs[i]);
  }
  const siblings = Array.from(body.childNodes);
  const idx = siblings.indexOf(el);
  const refNode = idx >= 0 && idx + 1 < siblings.length ? siblings[idx + 1] : null;
  body.insertBefore(newP, refNode);
  return true;
}

function splitGluedTrailingFromCaption(
  doc: Document,
  body: Element,
  el: Element
): boolean {
  const runs = getParagraphVisibleRuns(el);
  if (runs.length < 2) return false;

  let splitStart = -1;
  let acc = "";
  for (let i = 0; i < runs.length; i++) {
    const t = getRunText(runs[i]);
    if (
      i >= 1 &&
      /^(?:Tabel|Table|Gambar|Figure|Fig\.?)\s+(?:[A-Z]\.?\d+|\d+(?:\.\d+)*)\.\s+\S{3,}/.test(
        acc.trim()
      ) &&
      !/\b(?:CV|PT|UD|dan|atau|di|pada|untuk|dari|yang|dengan|oleh|ke|serta)$/i.test(
        acc.trim()
      )
    ) {
      const rest = runs
        .slice(i)
        .map((r) => getRunText(r))
        .join("")
        .trim();
      const isGluedLabelOrLeadIn =
        /^Tabel\s+[a-z][a-z0-9_]*:\s+\S/i.test(rest) ||
        (/^[A-Z][^.!?]{8,95}\s+adalah sebagai berikut\.$/i.test(rest));
      if (isGluedLabelOrLeadIn) {
        splitStart = i;
        break;
      }
    }
    acc += t;
  }

  if (splitStart <= 0) return false;
  const newP = doc.createElementNS(W_NS, "w:p");
  let skippedLeadingSpace = false;
  for (let i = splitStart; i < runs.length; i++) {
    const txt = getRunText(runs[i]);
    if (!skippedLeadingSpace && !txt.trim()) {
      runs[i].parentNode?.removeChild(runs[i]);
      skippedLeadingSpace = true;
      continue;
    }
    skippedLeadingSpace = true;
    newP.appendChild(runs[i]);
  }
  const siblings = Array.from(body.childNodes);
  const idx = siblings.indexOf(el);
  const refNode = idx >= 0 && idx + 1 < siblings.length ? siblings[idx + 1] : null;
  body.insertBefore(newP, refNode);
  return true;
}

function healPdfLayoutArtifacts(
  doc: Document,
  body: Element,
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  bulletNumKeys: Set<string> = new Set()
): void {
  const initialBlocks = classifyDocumentBlocks(
    getBodyChildren(body),
    rule,
    styleCtx,
    bulletNumKeys
  );

  // 1. Pisahkan sub-bab bold yang menempel di ujung paragraf isi, serta paragraf/label yang sempat menempel di ujung caption
  for (const blk of initialBlocks) {
    if (blk.role === "body" && blk.el.localName === "p") {
      splitTrailingSubheadingFromBody(doc, body, blk.el);
    } else if (blk.role === "caption" && blk.el.localName === "p") {
      splitGluedTrailingFromCaption(doc, body, blk.el);
    }
  }

  // 2. Hapus artefak nomor halaman PDF yang tertanam di body (1, 23, 24, 2735, 2836, dst.)
  let blocks = classifyDocumentBlocks(
    getBodyChildren(body),
    rule,
    styleCtx,
    bulletNumKeys
  );
  for (const blk of blocks) {
    if (blk.role === "pdf-page-artifact" && blk.el.parentNode === body) {
      body.removeChild(blk.el);
    }
  }

  // 3. Gabungkan caption multi-baris ("Gambar 5... CV" + "Garuda Sriwijaya Cutting") dan kalimat body terpotong PDF wrap
  blocks = classifyDocumentBlocks(
    getBodyChildren(body),
    rule,
    styleCtx,
    bulletNumKeys
  );
  const toRemove: Element[] = [];
  let activeMergeTarget: ClassifiedBlock | null = null;

  for (let i = 0; i < blocks.length; i++) {
    const cur = blocks[i];
    if (cur.role === "caption-cont" && activeMergeTarget?.role === "caption") {
      mergeParagraphInto(activeMergeTarget.el, cur.el, doc);
      toRemove.push(cur.el);
      continue;
    }

    if (
      activeMergeTarget &&
      (activeMergeTarget.role === "list" || activeMergeTarget.role === "body") &&
      cur.role === "body"
    ) {
      const targetP = activeMergeTarget.el;
      const targetPr = findDirectChild(targetP, "pPr");
      const targetHasSect = Boolean(targetPr && findDirectChild(targetPr, "sectPr"));
      const curPr = findDirectChild(cur.el, "pPr");
      const curHasSect = Boolean(curPr && findDirectChild(curPr, "sectPr"));
      const hasShd = Boolean(
        (targetPr && findDirectChild(targetPr, "shd")) ||
          (curPr && findDirectChild(curPr, "shd"))
      );

      if (!targetHasSect && !hasShd && !hasParagraphDrawing(targetP) && !hasParagraphDrawing(cur.el)) {
        const txtA = getParagraphText(targetP);
        const txtB = cur.text;
        const isSplitTableRef =
          txtA.length >= 40 &&
          /\b(Tabel|Table|Gambar|Figure|Bab|Pasal|Ayat|Lampiran)\s*$/i.test(txtA) &&
          /^\d{1,3}\.?$/.test(txtB);
        const endsIncompletePhrase =
          txtA.length >= 40 &&
          !/[.:!?;)]$/.test(txtA) &&
          !/:\s*[^:]{1,45}$/.test(txtA) &&
          /\b(pada|di|ke|dari|dan|atau|menjadi|oleh|untuk|yang|adalah|sebagai|dalam|dengan|serta|berupa|bahwa|karena|DFD|ERD|Pemecahan)\s*$/i.test(
            txtA
          );

        if (isSplitTableRef || endsIncompletePhrase) {
          mergeParagraphInto(targetP, cur.el, doc);
          toRemove.push(cur.el);
          if (curHasSect && targetPr) {
            const sect = findDirectChild(curPr!, "sectPr");
            if (sect) targetPr.appendChild(sect);
          }
          continue;
        }
      }
    }

    activeMergeTarget = cur;
  }

  for (const r of toRemove) {
    if (r.parentNode === body) body.removeChild(r);
  }

  // 4. Gabungkan tabel yang terbelah tepat oleh jeda halaman PDF (Lampiran A ber-header berulang, atau System Request lanjutan)
  const children = getBodyChildren(body);
  const removedTables = new Set<Element>();
  const removedBetween = new Set<Element>();

  for (let i = 0; i < children.length; i++) {
    const elA = children[i];
    if (elA.localName !== "tbl" || removedTables.has(elA)) continue;

    // Cari tabel berikutnya dengan mengabaikan paragraf kosong
    let j = i + 1;
    const between: Element[] = [];
    while (
      j < children.length &&
      children[j].localName === "p" &&
      !getParagraphText(children[j]) &&
      !hasParagraphDrawing(children[j]) &&
      !findDirectChild(findDirectChild(children[j], "pPr") ?? children[j], "sectPr")
    ) {
      between.push(children[j]);
      j++;
    }
    if (j >= children.length || children[j].localName !== "tbl") continue;
    const elB = children[j];

    const gA = getGridColWidths(elA);
    const gB = getGridColWidths(elB);
    const sameGrid =
      gA.length >= 2 &&
      gA.length === gB.length &&
      gA.every((w, k) => Math.abs(w - gB[k]) <= 120);
    if (!sameGrid) continue;

    const rowsA = findDirectChildren(elA, "tr");
    const rowsB = findDirectChildren(elB, "tr");
    if (rowsA.length === 0 || rowsB.length === 0) continue;

    const hdrA = getRowCellTexts(rowsA[0]);
    const hdrB = getRowCellTexts(rowsB[0]);
    const sameRepeatedHeader =
      hdrA.length === hdrB.length &&
      hdrA.every((t, k) => t.toLowerCase() === hdrB[k].toLowerCase()) &&
      rowsB.length >= 2;
    const isBlankLeftContinuation =
      gA.length === 2 && hdrB.length === 2 && hdrB[0] === "" && hdrB[1].length > 0;

    if (sameRepeatedHeader) {
      for (let r = 1; r < rowsB.length; r++) {
        elA.appendChild(rowsB[r]);
      }
      removedTables.add(elB);
      between.forEach((b) => removedBetween.add(b));
    } else if (isBlankLeftContinuation) {
      const lastRowCells = findDirectChildren(rowsA[rowsA.length - 1], "tc");
      const contRowCells = findDirectChildren(rowsB[0], "tc");
      if (lastRowCells.length === 2 && contRowCells.length === 2) {
        for (const cp of findDirectChildren(contRowCells[1], "p")) {
          // Bersihkan bold nyasar jika tabel pecahan pernah dicat header oleh versi lama
          for (const run of getParagraphVisibleRuns(cp)) {
            const rPr = findDirectChild(run, "rPr");
            if (rPr) {
              removeDirectChildren(rPr, "b");
              removeDirectChildren(rPr, "bCs");
            }
          }
          lastRowCells[1].appendChild(cp);
        }
      }
      for (let r = 1; r < rowsB.length; r++) {
        elA.appendChild(rowsB[r]);
      }
      removedTables.add(elB);
      between.forEach((b) => removedBetween.add(b));
    }
  }

  for (const el of removedBetween) {
    if (el.parentNode === body) body.removeChild(el);
  }
  for (const tbl of removedTables) {
    if (tbl.parentNode === body) body.removeChild(tbl);
  }
}

export async function autoFixDocx(
  file: File,
  rule: FormatRule
): Promise<Blob> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) {
    throw new Error("File .docx tidak valid (word/document.xml tidak ditemukan).");
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) {
    throw new Error("Struktur XML pada word/document.xml rusak atau tidak valid.");
  }

  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc);
  const numberingFile = zip.file("word/numbering.xml");
  const numberingDoc = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const bulletNumKeys = parseBulletNumKeys(numberingDoc);

  const isTwoColumn = rule.columns === 2;
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) throw new Error("Struktur <w:body> tidak ditemukan.");

  // 1. Ukuran Kertas, Margin, dan Kolom pada setiap <w:sectPr> dengan urutan OOXML XSD yang valid
  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const targetPaper = getEffectivePaperDims(rule);
  const colGapTwip = cmToTwip(rule.columnGapCm ?? (isTwoColumn ? 0.64 : 0.64));
  const sectionMaxWidthEmu: number[] = [];
  const sectionPrintableTwip: number[] = [];

  for (let s = 0; s < sectPrs.length; s++) {
    const sectPr = sectPrs[s];
    const pgSz = getOrCreateOrderedChild(doc, sectPr, "pgSz", SECTPR_SEQUENCE);
    const isLandscape = getWAttr(pgSz, "orient") === "landscape";
    const sectW = isLandscape ? targetPaper.h : targetPaper.w;
    const sectH = isLandscape ? targetPaper.w : targetPaper.h;
    setWAttr(pgSz, "w", String(sectW));
    setWAttr(pgSz, "h", String(sectH));

    const pgMar = getOrCreateOrderedChild(doc, sectPr, "pgMar", SECTPR_SEQUENCE);
    const leftTwip = cmToTwip(rule.marginsCm.left);
    const rightTwip = cmToTwip(rule.marginsCm.right);
    setWAttr(pgMar, "top", String(cmToTwip(rule.marginsCm.top)));
    setWAttr(pgMar, "bottom", String(cmToTwip(rule.marginsCm.bottom)));
    setWAttr(pgMar, "left", String(leftTwip));
    setWAttr(pgMar, "right", String(rightTwip));

    const isFrontMatterSection = sectPrs.length > 1 && s === 0;
    const targetCols = isFrontMatterSection ? 1 : rule.columns;
    const cols = getOrCreateOrderedChild(doc, sectPr, "cols", SECTPR_SEQUENCE);
    setWAttr(cols, "num", String(targetCols));
    setWAttr(cols, "space", String(colGapTwip));
    sortChildrenBySequence(sectPr, SECTPR_SEQUENCE);

    const colPrintableTwip =
      targetCols === 2
        ? Math.max(2400, Math.floor((sectW - leftTwip - rightTwip - colGapTwip) / 2))
        : Math.max(3600, sectW - leftTwip - rightTwip);
    sectionPrintableTwip.push(colPrintableTwip);
    sectionMaxWidthEmu.push(colPrintableTwip * 635);
  }

  const fallbackWidthEmu = getTableTargetWidthTwip(rule) * 635;

  // 2. Pulihkan struktur yang terbelah akibat konversi PDF / proses lama lalu klasifikasikan ulang
  healPdfLayoutArtifacts(doc, body, rule, styleCtx, bulletNumKeys);
  const blocks: ClassifiedBlock[] = classifyDocumentBlocks(
    getBodyChildren(body),
    rule,
    styleCtx,
    bulletNumKeys
  );

  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
  const h2HalfPt = Math.round(rule.headings.h2Pt * 2);
  const h3HalfPt = Math.round(rule.headings.h3Pt * 2);
  const captionHalfPt = Math.round(
    (rule.caption?.fontSizePt ?? Math.max(8, rule.fontSizePt - 1)) * 2
  );
  const lineTwip = Math.round(rule.lineSpacing * 240);
  const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
  const firstLineTwip = cmToTwip(rule.firstLineIndentCm);
  const bodyAlign = rule.justifyBody ? "both" : "left";
  const h1Align = rule.headings.h1Center ? "center" : "left";
  const h1Bold = rule.headings.h1Bold !== false;
  const h1Color = rule.headings.h1Color ?? "000000";

  let prevWasBabOnly = false;
  let fixPrevWasHeading = false;
  let currentSectionLeftIndent = 0;
  const emptyToRemove: Element[] = [];
  const removedSet = new Set<Element>();

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const blk = blocks[bIdx];
    const el = blk.el;

    if (blk.role === "cover-table" || blk.role === "layout-table") {
      normalizeCoverTable(doc, el, rule, blk.role === "layout-table");
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "table") {
      normalizeTable(doc, el, rule, sectionPrintableTwip[blk.sectionIndex]);
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (el.localName !== "p") continue;
    if (blk.role === "hidden-anchor" || blk.role === "protected-empty") {
      prevWasBabOnly = false;
      continue;
    }

    if (blk.role === "empty" || blk.role === "pdf-page-artifact") {
      emptyToRemove.push(el);
      removedSet.add(el);
      continue;
    }

    const pPr = getOrCreateFirstChild(doc, el, "pPr");
    const maxImgEmu = sectionMaxWidthEmu[blk.sectionIndex] ?? fallbackWidthEmu;
    if (hasParagraphDrawing(el)) {
      fitInlineImagesToWidth(el, maxImgEmu);
    }

    if (blk.role === "media") {
      clearHeadingStyle(pPr);
      setAlignment(doc, pPr, "center");
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setSpacing(doc, pPr, 240, 80, 80);
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    // Blok Kode / SQL: jaga spasi indentasi awal, font monospace, rata kiri, tanpa justify/firstLine
    if (blk.role === "code") {
      clearHeadingStyle(pPr);
      removeDirectChildren(pPr, "outlineLvl");
      removeDirectChildren(pPr, "pageBreakBefore");
      removeDirectChildren(pPr, "keepNext");
      setAlignment(doc, pPr, "left");
      setIndent(doc, pPr, { left: currentSectionLeftIndent, firstLine: 0 });
      setSpacing(doc, pPr, 240, 0, 40);
      applyRunFormatting(doc, el, {
        font: "Consolas",
        sizeHalfPt: 19,
        color: "000000",
        bold: false,
        italic: false,
        caps: false,
      });
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "body" || blk.role === "bibliography") {
      stripLeadingIndentTab(el);
    }

    cleanSpacesInParagraph(el);
    const txt = getParagraphText(el);

    // A. Halaman Cover
    if (blk.role === "cover") {
      clearHeadingStyle(pPr);
      removeDirectChildren(pPr, "pageBreakBefore");

      if (!txt) {
        if (hasParagraphDrawing(el)) {
          setAlignment(doc, pPr, "center");
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
        }
        continue;
      }

      setAlignment(doc, pPr, "center");
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setSpacing(doc, pPr, lineTwip, 40, 100);

      const hasColon = txt.includes(":");
      const isSubtitle = /^(disusun untuk|diajukan sebagai|diajukan untuk)/i.test(txt);
      const isCoverHeading =
        !hasColon && txt === txt.toUpperCase() && /[A-Z]{3,}/.test(txt);
      const isYearLine = /^(?:19|20)\d{2}(?:\s*\/\s*(?:19|20)\d{2})?$/.test(txt);

      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: isCoverHeading ? Math.max(h1HalfPt, 26) : bodyHalfPt,
        color: "000000",
        bold: isCoverHeading || isYearLine ? true : false,
        italic: isSubtitle ? true : false,
        caps: false,
      });
      continue;
    }

    // B. Header Artikel / Paper / MLA (tanpa cover terpisah)
    if (blk.role === "paper-header") {
      clearHeadingStyle(pPr);
      const jcCurrent =
        getWAttr(findDirectChild(pPr, "jc"), "val") ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
        "left";
      // Untuk MLA, 4 baris awal rata kiri, baris judul (biasanya baris ke-5 / lebih panjang / sudah center) rata tengah
      const targetJc =
        rule.id === "mla-standar"
          ? jcCurrent === "center" || blk.index >= 4
            ? "center"
            : "left"
          : jcCurrent;
      setAlignment(doc, pPr, targetJc);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      applyRunFormatting(doc, el, {
        font,
        color:
          rule.headings.h1Color && blk.index === 0
            ? rule.headings.h1Color
            : "000000",
      });
      continue;
    }

    // C. Judul ulang APA halaman 2
    if (blk.role === "title-repeat") {
      clearHeadingStyle(pPr);
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      if (blk.hasPageBreak) {
        getOrCreateOrderedChild(doc, pPr, "pageBreakBefore", PPR_SEQUENCE);
      }
      setAlignment(doc, pPr, "center");
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setSpacing(doc, pPr, lineTwip, 0, spaceAfterTwip);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        bold: true,
        italic: false,
        caps: false,
      });
      continue;
    }

    // D. Daftar Isi (TOC)
    if (blk.role === "toc") {
      const hasCorruptedHeading =
        /^(?:heading|judul|caption)/i.test(blk.pStyleVal) ||
        findDirectChild(pPr, "pageBreakBefore") !== null ||
        findDirectChild(pPr, "outlineLvl") !== null ||
        getWAttr(findDirectChild(pPr, "jc"), "val") === "center";
      if (hasCorruptedHeading) {
        clearHeadingStyle(pPr);
        removeDirectChildren(pPr, "outlineLvl");
        removeDirectChildren(pPr, "pageBreakBefore");
        removeDirectChildren(pPr, "keepNext");
        setAlignment(doc, pPr, "left");
        const isLvl1Toc = /^\s*(BAB\b|DAFTAR\b|KATA\b|LAMPIRAN\b|RINGKASAN\b)/i.test(txt);
        setIndent(doc, pPr, {
          left: isLvl1Toc ? 0 : /^\s*(?:\d+\.|[A-Z]\.\d+)/.test(txt) ? 340 : 0,
          firstLine: 0,
        });
        setSpacing(doc, pPr, Math.min(lineTwip, 300), isLvl1Toc ? 60 : 0, 40);
      }
      if (findDirectChild(pPr, "tabs")) {
        for (const r of getParagraphVisibleRuns(el)) {
          const tNodes = findDirectChildren(r, "t");
          for (const t of tNodes) {
            const val = t.textContent ?? "";
            const tabIdx = val.indexOf("\t");
            if (tabIdx !== -1) {
              const beforeTxt = val.slice(0, tabIdx);
              const afterTxt = val.slice(tabIdx + 1);
              const nextSib = t.nextSibling;
              if (beforeTxt.length > 0) {
                t.textContent = beforeTxt;
              } else if (t.parentNode === r) {
                r.removeChild(t);
              }
              const tabEl = doc.createElementNS(W_NS, "w:tab");
              r.insertBefore(tabEl, nextSib);
              if (afterTxt.length > 0) {
                const afterT = doc.createElementNS(W_NS, "w:t");
                afterT.textContent = afterTxt;
                r.insertBefore(afterT, nextSib);
              }
              break;
            }
          }
        }
      }
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // E. Abstrak pada artikel ilmiah
    if (blk.role === "abstract-heading") {
      fixPrevWasHeading = false;
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      removeDirectChildren(pPr, "pageBreakBefore");
      const absJc =
        rule.id === "jurnal-sinta" || rule.headings.h1Center ? "center" : "left";
      setAlignment(doc, pPr, absJc);
      applyRunFormatting(doc, el, {
        font,
        color: "000000",
        bold: true,
      });
      continue;
    }

    if (blk.role === "abstract-body") {
      fixPrevWasHeading = false;
      setAlignment(doc, pPr, bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        color: "000000",
      });
      continue;
    }

    // F. Heading 1 & TOC Heading
    if (blk.role === "h1" || blk.role === "toc-heading") {
      currentSectionLeftIndent = 0;

      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading1");
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);

      const isBibHeading = BIB_HEADING_RE.test(txt);
      const wantsPageBreak = isBibHeading
        ? Boolean(rule.bibliography?.pageBreakBefore)
        : Boolean(rule.headings.h1PageBreak);

      const usePageBreak =
        wantsPageBreak &&
        !prevWasBabOnly &&
        !blk.precededBySectionBreak &&
        blk.index > 0;

      if (usePageBreak) {
        // Cegah halaman kosong ganda jika blok sebelumnya sudah mengakhiri dengan manual page break
        for (let k = bIdx - 1; k >= 0; k--) {
          const prevBlk = blocks[k];
          if (removedSet.has(prevBlk.el)) continue;
          if (prevBlk.role === "protected-empty") {
            const prevPr = findDirectChild(prevBlk.el, "pPr");
            const prevHasSect = Boolean(prevPr && findDirectChild(prevPr, "sectPr"));
            if (!prevHasSect && prevBlk.hasPageBreak && !hasParagraphDrawing(prevBlk.el)) {
              emptyToRemove.push(prevBlk.el);
              removedSet.add(prevBlk.el);
              continue;
            }
          }
          if (prevBlk.el.localName === "p" && prevBlk.hasPageBreak) {
            stripTrailingPageBreak(prevBlk.el);
          }
          break;
        }
        const pbb = getOrCreateOrderedChild(doc, pPr, "pageBreakBefore", PPR_SEQUENCE);
        removeWAttr(pbb, "val");
      } else {
        removeDirectChildren(pPr, "pageBreakBefore");
      }

      const beforeTwip =
        wantsPageBreak || blk.index === 0 || blk.precededBySectionBreak
          ? 0
          : rule.spaceAfterPt === 0
          ? 0
          : 180;
      const afterTwip = BAB_ONLY_RE.test(txt)
        ? 60
        : rule.spaceAfterPt === 0
        ? 0
        : rule.columns === 2
        ? 60
        : 160;

      setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, h1Align);

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "0");

      if (rule.headings.h1Uppercase) {
        uppercaseParagraphText(el);
      }

      if (stylesDoc) {
        clearRunStyleOverrides(el);
      } else {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: h1HalfPt,
          color: h1Color,
          bold: h1Bold,
          italic: false,
          caps: Boolean(rule.headings.h1Uppercase),
        });
      }

      prevWasBabOnly = BAB_ONLY_RE.test(txt);
      fixPrevWasHeading = true;
      continue;
    }

    prevWasBabOnly = false;

    // G. Heading 2, 3, 4
    if (blk.role === "h2" || blk.role === "h3" || blk.role === "h4") {
      const hNum = blk.role === "h2" ? 2 : blk.role === "h3" ? 3 : 4;
      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", `Heading${hNum}`);
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      removeDirectChildren(pPr, "pageBreakBefore");

      const leftIndent =
        hNum === 2
          ? 0
          : hNum === 3
          ? rule.headings.indentSubheadings
            ? 340
            : 0
          : rule.headings.indentSubheadings
          ? 680
          : 0;

      currentSectionLeftIndent = rule.headings.indentBodyUnderSubheadings
        ? leftIndent
        : 0;

      const isBold = hNum === 4 && rule.headings.indentSubheadings ? false : true;
      const headingSize = hNum === 2 ? h2HalfPt : h3HalfPt;

      const beforeTwip =
        rule.spaceAfterPt === 0 ? 0 : hNum === 2 ? 200 : hNum === 3 ? 160 : 120;
      const afterTwip = rule.spaceAfterPt === 0 ? 0 : 80;

      const hasOutlineNumPr = getActiveNumPrInfo(pPr) !== null;

      setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
      if (!hasOutlineNumPr) {
        setIndent(doc, pPr, { left: leftIndent, firstLine: 0 });
      }
      setAlignment(doc, pPr, "left");

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", String(hNum - 1));

      if (stylesDoc) {
        clearRunStyleOverrides(el);
      } else {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: headingSize,
          color: "000000",
          bold: isBold,
          italic: false,
          caps: false,
        });
      }
      fixPrevWasHeading = true;
      continue;
    }

    // Semua blok di bawah ini bukan heading -> pastikan tidak tertinggal pStyle Heading* kotor
    clearHeadingStyle(pPr);

    // H. Daftar Pustaka / References / Works Cited / Bibliography
    if (blk.role === "bibliography") {
      fixPrevWasHeading = false;
      removeDirectChildren(pPr, "pageBreakBefore");
      const bibLineTwip = Math.round(
        (rule.bibliography?.lineSpacing ?? (rule.lineSpacing >= 2 ? 2.0 : 1.15)) * 240
      );
      const bibAfterTwip = Math.round((rule.bibliography?.spaceAfterPt ?? 6) * 20);
      const bibHalfPt = Math.round(
        (rule.bibliography?.fontSizePt ?? rule.fontSizePt) * 2
      );
      const bibIndent = isTwoColumn ? 283 : 720;

      setSpacing(doc, pPr, bibLineTwip, 0, bibAfterTwip);
      setIndent(doc, pPr, { left: bibIndent, hanging: bibIndent });
      setAlignment(doc, pPr, bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bibHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // I. Caption Tabel / Gambar
    if (blk.role === "caption" || blk.role === "caption-cont") {
      fixPrevWasHeading = false;
      if (/^(Tabel|Table)\b/i.test(txt)) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      setSpacing(doc, pPr, 276, 80, 80);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, "center");
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: true,
        italic: false,
        caps: false,
      });
      continue;
    }

    // J. Blok Tanda Tangan & Halaman Pengesahan
    if (blk.role === "signature") {
      fixPrevWasHeading = false;
      const existingJc = getWAttr(findDirectChild(pPr, "jc"), "val");
      const targetSigJc =
        existingJc === "center" || existingJc === "right" ? existingJc : "right";
      setSpacing(doc, pPr, lineTwip, 40, 80);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, targetSigJc);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // K. List bawaan Word, list manual, & item definisi ber-lead-in bold
    if (blk.role === "list") {
      fixPrevWasHeading = false;
      const numPr = findDirectChild(pPr, "numPr");
      const hasNumPr = numPr !== null;
      const existingInd = findDirectChild(pPr, "ind");
      const ilvlVal = Number(
        getWAttr(numPr ? findDirectChild(numPr, "ilvl") : null, "val") ?? 0
      );
      const indLeft = Number(getWAttr(existingInd, "left") ?? 0);
      const indHanging = Number(getWAttr(existingInd, "hanging") ?? 0);
      const isCorruptBibIndent =
        hasNumPr && ilvlVal === 0 && indLeft === 720 && indHanging === 720;

      if (!hasNumPr && /^[•●○▪▫]/.test(txt)) {
        // Bersihkan run tab kotor di awal paragraf bullet hasil konversi PDF sebelum tanda "•"
        for (const r of getParagraphVisibleRuns(el)) {
          if (getRunText(r).trim().length > 0) break;
          if (findDirectChild(r, "tab")) {
            r.parentNode?.removeChild(r);
          }
        }
        removeDirectChildren(pPr, "tabs");
      }
      setSpacing(doc, pPr, lineTwip, 0, Math.min(60, spaceAfterTwip));
      if (!hasNumPr || !existingInd || isCorruptBibIndent) {
        setIndent(doc, pPr, {
          left: currentSectionLeftIndent + 340,
          hanging: 340,
        });
      }
      setAlignment(doc, pPr, blk.hasSoftBreak ? "left" : bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // L. Paragraf Isi Standar
    const isFirstAfterHeading = fixPrevWasHeading;
    fixPrevWasHeading = false;
    const bodySpec = getBodyParagraphLayoutSpec(
      txt,
      blk.hasSoftBreak,
      isFirstAfterHeading,
      rule
    );
    setSpacing(doc, pPr, lineTwip, 0, spaceAfterTwip);
    setIndent(doc, pPr, {
      left: currentSectionLeftIndent,
      firstLine: bodySpec.useFirstLineIndent ? firstLineTwip : 0,
    });
    setAlignment(doc, pPr, bodySpec.align);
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

  // Pastikan setiap <w:t> dengan spasi tepi memiliki xml:space="preserve"
  preserveAllWhitespaceInDoc(doc);
  zip.file("word/document.xml", serializer.serializeToString(doc), {
    createFolders: false,
  });

  if (stylesDoc) {
    syncStylesXml(stylesDoc, rule);
    preserveAllWhitespaceInDoc(stylesDoc);
    zip.file("word/styles.xml", serializer.serializeToString(stylesDoc), {
      createFolders: false,
    });
  }

  // Rapikan font pada header & footer agar tidak tertinggal font tema lama
  for (const name of Object.keys(zip.files)) {
    if (/^word\/(header|footer)\d*\.xml$/i.test(name)) {
      const part = zip.file(name);
      if (!part) continue;
      const hfDoc = parser.parseFromString(await part.async("text"), "application/xml");
      if (hfDoc.getElementsByTagName("parsererror").length === 0) {
        normalizeHeaderFooterXml(hfDoc, font);
        zip.file(name, serializer.serializeToString(hfDoc), {
          createFolders: false,
        });
      }
    }
  }

  // Hapus entri folder kosong di arsip ZIP (rekomendasi skill docx agar aman untuk co-editing Word/cloud)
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

export const fixDocx = autoFixDocx;
