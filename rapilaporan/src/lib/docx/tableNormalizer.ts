import { type FormatRule } from "@/types/format";
import { ROW_SEQUENCE, TBLPR_SEQUENCE, TCPR_SEQUENCE, TRPR_SEQUENCE, W_NS, applyRunFormatting, cleanSpacesInParagraph, clearHeadingStyle, findDirectChild, findDirectChildren, getOrCreateFirstChild, getOrCreateOrderedChild, getParagraphText, getWAttr, hasParagraphDrawing, removeDirectChildren, setAlignment, setIndent, setSpacing, setWAttr, sortChildrenBySequence } from "../ooxml";
import { isManualListText } from "../docxClassifier";
import {
  computeTocLeftTwip,
  hasApaTableBorders,
  isDarkHexFill,
  isSignatureOrApprovalTable,
  getTableTargetWidthTwip,
  fitInlineImagesToWidth,
} from "./sharedHelpers";

export const TABLE_HEADER_KEYWORDS_RE =
  /^(no|kode|id|aspek|indikator|metric|model|check|topik|entitas|use\s*case|unit\s*kerja|pihak|pertimbangan|aktor|tahap|manfaat|komponen|modul|jenis|kategori|bagian|peran|masalah|penyebab|dampak|akar\s*masalah|pertanyaan|jawaban|item|parameter|variabel|metode|kegiatan|tahapan|uraian|fitur|fungsi|atribut|attribute|entity|simbol|notasi|istilah)\b/i;

export function getRowCellTexts(tr: Element): string[] {
  return findDirectChildren(tr, "tc").map((tc) =>
    findDirectChildren(tc, "p")
      .map((p) => getParagraphText(p))
      .join(" ")
      .trim()
  );
}

export function isKeyValueFormTable(rows: Element[]): boolean {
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

export function isTableHeaderRow(rows: Element[]): boolean {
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

export function getGridColWidths(tbl: Element): number[] {
  const tblGrid = findDirectChild(tbl, "tblGrid");
  if (!tblGrid) return [];
  return findDirectChildren(tblGrid, "gridCol").map((gc) =>
    Number(getWAttr(gc, "w") ?? 0)
  );
}

export const CELL_BULLET_START_RE = /^([•●○▪▫]\s*\S|[-–—*]\s+\S)/;

export function estimateTextWidthDxa(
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

export function getMaxSegmentWidthDxa(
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

export function syncTblGridAndRowWidths(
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

export function clearNonNormalTableCellStyle(pPr: Element): void {
  clearHeadingStyle(pPr);
  const pStyle = findDirectChild(pPr, "pStyle");
  if (pStyle) {
    const val = (getWAttr(pStyle, "val") ?? "").toLowerCase();
    if (val && val !== "normal") {
      pPr.removeChild(pStyle);
    }
  }
}

export function healTableCellParagraphs(tc: Element): void {
  const rawPs = findDirectChildren(tc, "p");
  if (rawPs.length > 1) {
    for (const cp of rawPs) {
      if (!getParagraphText(cp) && !hasParagraphDrawing(cp)) {
        tc.removeChild(cp);
      }
    }
  }
}

export function scaleWeightsToTotal(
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

export function computeOptimalColWidthsDxa(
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

export function normalizeCoverTable(
  doc: Document,
  tbl: Element,
  rule: FormatRule,
  preserveLayoutStyle = false,
  isTocTable = false,
  contextHeadingText?: string
): void {
  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const isSignatureTbl =
    !isTocTable && isSignatureOrApprovalTable(tbl, contextHeadingText);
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
    for (let cIdx = 0; cIdx < cells.length; cIdx++) {
      const tc = cells[cIdx];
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
        const rawTxtBeforeClean = getParagraphText(cp);
        const prePPr = findDirectChild(cp, "pPr");
        const preLeftTwip = Number(
          getWAttr(prePPr ? findDirectChild(prePPr, "ind") : null, "left") ?? 0
        );
        if (hasParagraphDrawing(cp)) {
          fitInlineImagesToWidth(cp, spanWidth * 635);
        }
        cleanSpacesInParagraph(cp);
        const txt = getParagraphText(cp);
        const pPr = getOrCreateFirstChild(doc, cp, "pPr");
        clearNonNormalTableCellStyle(pPr);

        if (!txt && hasParagraphDrawing(cp)) {
          setAlignment(doc, pPr, "center");
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
          setSpacing(doc, pPr, isSignatureTbl ? 360 : 240, 20, 20);
          continue;
        }

        const tocLeft =
          isTocTable && cIdx === 0
            ? computeTocLeftTwip(rawTxtBeforeClean, preLeftTwip)
            : 0;
        setIndent(doc, pPr, { left: tocLeft, firstLine: 0 });
        removeDirectChildren(pPr, "tabs");
        setSpacing(doc, pPr, isSignatureTbl ? 360 : 240, 20, 20);
        const existingJc = getWAttr(findDirectChild(pPr, "jc"), "val");
        const isCenteredCoverCell = /^\d{1,2}\.?$/.test(txt) || txt === ":";
        const isTocPageNumCell =
          isTocTable && cIdx === cells.length - 1 && /^(?:[ivxlcdm]+|\d+)$/i.test(txt);
        setAlignment(
          doc,
          pPr,
          isTocTable && cIdx === 0
            ? "left"
            : isTocPageNumCell
            ? existingJc || "right"
            : preserveLayoutStyle && existingJc
            ? existingJc
            : isCenteredCoverCell
            ? "center"
            : "left"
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

export function normalizeTable(
  doc: Document,
  tbl: Element,
  rule: FormatRule,
  sectionPrintableTwip?: number,
  isTocTable = false,
  contextHeadingText?: string
): void {
  const font = rule.fontFamily;
  const isTwoColumn = rule.columns === 2;
  const targetColW = sectionPrintableTwip ?? getTableTargetWidthTwip(rule);

  let rows = findDirectChildren(tbl, "tr");
  if (rows.length === 0) return;

  const isSingleCellPlaceholder =
    !isTocTable &&
    rows.length === 1 &&
    findDirectChildren(rows[0], "tc").length === 1 &&
    /^\s*\[[\s\S]+\]\s*$/.test(getRowCellTexts(rows[0]).join("").trim());
  const isSignatureTbl =
    !isTocTable && !isSingleCellPlaceholder && isSignatureOrApprovalTable(tbl, contextHeadingText);
  const isKeyValue = !isSignatureTbl && !isSingleCellPlaceholder && isKeyValueFormTable(rows);
  const hasHeader = !isSignatureTbl && !isKeyValue && !isSingleCellPlaceholder && isTableHeaderRow(rows);
  const isApaTable = !isSingleCellPlaceholder && hasApaTableBorders(rule);

  let headerRowCount = hasHeader ? 1 : 0;
  if (hasHeader && rows.length >= 3) {
    const r0Cells = findDirectChildren(rows[0], "tc");
    const r0HasSpans = r0Cells.some((tc) => {
      const tcPr = findDirectChild(tc, "tcPr");
      const gs = Number(
        getWAttr(tcPr ? findDirectChild(tcPr, "gridSpan") : null, "val") ?? 1
      );
      const vm = getWAttr(tcPr ? findDirectChild(tcPr, "vMerge") : null, "val");
      return gs > 1 || vm === "restart";
    });
    if (r0HasSpans) {
      const r1Cells = findDirectChildren(rows[1], "tc");
      const r1HasVMergeCont = r1Cells.some((tc) => {
        const tcPr = findDirectChild(tc, "tcPr");
        const vmEl = tcPr ? findDirectChild(tcPr, "vMerge") : null;
        return Boolean(vmEl && getWAttr(vmEl, "val") !== "restart");
      });
      if (r1HasVMergeCont) {
        headerRowCount = 2;
      }
    }
  }

  let hasExistingHorizTcBorder = false;
  let hasExistingVertTcBorder = false;
  if (isApaTable) {
    for (const tr of rows) {
      for (const tc of findDirectChildren(tr, "tc")) {
        const tcPr = findDirectChild(tc, "tcPr");
        const tcb = tcPr ? findDirectChild(tcPr, "tcBorders") : null;
        if (!tcb) continue;
        for (const side of ["top", "bottom", "insideH"]) {
          const bEl = findDirectChild(tcb, side);
          const v = getWAttr(bEl, "val");
          if (v && v !== "none" && v !== "nil") hasExistingHorizTcBorder = true;
        }
        for (const side of ["left", "right", "insideV"]) {
          const bEl = findDirectChild(tcb, side);
          const v = getWAttr(bEl, "val");
          if (v && v !== "none" && v !== "nil") hasExistingVertTcBorder = true;
        }
      }
    }
  }
  const preserveExistingApaTcBorders =
    isApaTable && hasExistingHorizTcBorder && !hasExistingVertTcBorder;

  // Hapus baris header duplikat di tengah tabel (sisa pecah halaman konversi PDF)
  if (hasHeader && rows.length >= 3) {
    const r0Norm = getRowCellTexts(rows[0]).map((s) =>
      s.replace(/\s+/g, " ").trim().toLowerCase()
    );
    if (r0Norm.length >= 2 && r0Norm.filter(Boolean).length >= 2) {
      for (let r = rows.length - 1; r >= headerRowCount; r--) {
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

  // Pertahankan setiap paragraf <w:p> di dalam sel tabel agar daftar/atribut & rincian multi-baris tetap terpisah
  rows.forEach((tr) => {
    for (const tc of findDirectChildren(tr, "tc")) {
      healTableCellParagraphs(tc);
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

  const hasExplicitTableFont = rule.table?.fontSizePt !== undefined;
  const baseTablePt =
    rule.table?.fontSizePt ?? (isTwoColumn ? 8 : Math.max(9, Math.min(10, rule.fontSizePt - 1)));
  const tableFontPt =
    !isTwoColumn && maxGridCols >= 8
      ? Math.min(baseTablePt, 8)
      : !isTwoColumn && !hasExplicitTableFont && maxGridCols >= 5
      ? Math.min(baseTablePt, 9)
      : baseTablePt;
  const hPad = maxGridCols >= 8 ? 45 : maxGridCols >= 5 ? 75 : 110;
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

  // Tentukan kolom mana yang berisi seluruhnya data pendek / kode (<= 7 char atau NIM atau angka desimal) untuk diratakan tengah
  const colAllShortCentered = new Array<boolean>(maxGridCols).fill(!isKeyValue && maxGridCols >= 3);
  if (!isKeyValue && maxGridCols >= 3) {
    rows.forEach((tr, rIdx) => {
      if (rIdx < headerRowCount) return;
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
          ((txt.length <= 7 &&
            /^(\d+(?:[.,]\d+)?%?|\d+\.?|[A-Z]{1,3}-?\d{1,3}|[xX✓✔✗×\-—*]+|Dalam|Luar|Ya|Tidak|OK|PASS|FAIL|)$/i.test(
              txt
            )) ||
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

  const tableBorderColor = rule.table?.borderColor ?? "000000";
  removeDirectChildren(tblPr, "tblBorders");
  const borders = getOrCreateOrderedChild(doc, tblPr, "tblBorders", TBLPR_SEQUENCE);
  for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    const b = doc.createElementNS(W_NS, `w:${side}`);
    if (isApaTable || isSignatureTbl) {
      setWAttr(b, "val", "none");
      setWAttr(b, "sz", "0");
      setWAttr(b, "space", "0");
      setWAttr(b, "color", "auto");
    } else {
      setWAttr(b, "val", "single");
      setWAttr(b, "sz", "4");
      setWAttr(b, "space", "0");
      setWAttr(b, "color", tableBorderColor);
    }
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

  const cellFontHalfPt = isSignatureTbl
    ? Math.round(rule.fontSizePt * 2)
    : Math.round(tableFontPt * 2);
  const rawHeaderFill = rule.table?.headerFill ?? "EAEAEA";
  const headerFill =
    isSignatureTbl || isSingleCellPlaceholder || isApaTable || rawHeaderFill.toLowerCase() === "none"
      ? "auto"
      : rawHeaderFill;

  const isCompactTable =
    maxGridCols >= 8 ||
    rows.every((tr) =>
      findDirectChildren(tr, "tc").every(
        (tc) => getParagraphText(findDirectChild(tc, "p") ?? tc).length <= 28
      )
    );

  rows.forEach((tr, rIdx) => {
    removeDirectChildren(tr, "tblPrEx");
    const isHeader = rIdx < headerRowCount;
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
      if (!preserveExistingApaTcBorders) {
        removeDirectChildren(tcPr, "tcBorders");
        if (isApaTable && !isSignatureTbl) {
          const needTop = rIdx === 0;
          const needBottom =
            rIdx === rows.length - 1 ||
            (isHeader && (rIdx === headerRowCount - 1 || gridSpan > 1));
          if (needTop || needBottom) {
            const tcBorders = getOrCreateOrderedChild(
              doc,
              tcPr,
              "tcBorders",
              TCPR_SEQUENCE
            );
            const appendBorderSide = (side: "top" | "bottom") => {
              const b = doc.createElementNS(W_NS, `w:${side}`);
              setWAttr(b, "val", "single");
              setWAttr(b, "sz", "8");
              setWAttr(b, "space", "0");
              setWAttr(b, "color", "auto");
              tcBorders.appendChild(b);
            };
            if (needTop) appendBorderSide("top");
            if (needBottom) appendBorderSide("bottom");
          }
        }
      }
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
        const rawTxtBeforeClean = getParagraphText(cp);
        const prePPr = findDirectChild(cp, "pPr");
        const preLeftTwip = Number(
          getWAttr(prePPr ? findDirectChild(prePPr, "ind") : null, "left") ?? 0
        );
        if (hasParagraphDrawing(cp)) {
          fitInlineImagesToWidth(cp, spanWidth * 635);
        }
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
          !isTocTable &&
          (hasNumPr ||
            CELL_BULLET_START_RE.test(txt) ||
            (cellPs.length >= 2 && isManualListText(txt)));
        const existingJc = getWAttr(findDirectChild(pPr, "jc"), "val");
        setSpacing(doc, pPr, isSignatureTbl ? 360 : 240, 20, 20);
        if (isTocTable && cIdx === 0) {
          setIndent(doc, pPr, {
            left: computeTocLeftTwip(rawTxtBeforeClean, preLeftTwip),
            firstLine: 0,
          });
        } else if (isCellList) {
          setIndent(doc, pPr, { left: 260, hanging: 240 });
        } else {
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
        }

        const isShortCodeOrMark =
          !isSignatureTbl &&
          !isKeyValue &&
          !isTocTable &&
          ((gridSpan === 1 && colAllShortCentered[effectiveColIdx]) ||
            (txt.length <= 4 && /^\d+\.?$/.test(txt)));
        const targetCellJc = isSignatureTbl
          ? existingJc || "left"
          : isTocTable && cIdx === 0
            ? "left"
            : isHeader || isShortCodeOrMark
              ? "center"
              : "left";
        setAlignment(doc, pPr, targetCellJc);

        applyRunFormatting(doc, cp, {
          font,
          sizeHalfPt: cellFontHalfPt,
          color:
            isHeader && isDarkHexFill(headerFill)
              ? "FFFFFF"
              : "000000",
          bold: isSignatureTbl
            ? undefined
            : isSingleCellPlaceholder
              ? false
              : isHeader && !isApaTable
                ? true
                : isKeyLabelCell
                  ? true
                  : isKeyValue && rIdx === 0 && cIdx === 1
                    ? false
                    : undefined,
          italic: isSignatureTbl ? undefined : isHeader && !isApaTable ? false : undefined,
          caps: false,
        });
      }
    }
  });
}
