import { type FormatRule } from "@/types/format";
import { ResolvedStyleContext, W_NS, applyItalicSpansToParagraph, ensureXmlSpacePreserve, findDirectChild, findDirectChildren, getActiveNumPrInfo, getParagraphText, getParagraphVisibleRuns, getWAttr, hasParagraphDrawing, hasParagraphMath, isHyperlinkRun, resolveStyleProp } from "../ooxml";
import { BlockRole, ClassifiedBlock, MONOSPACE_FONT_RE, TEMPLATE_NOTE_RE, TEMPLATE_PLACEHOLDER_RE, getParagraphDominantMonospaceFont, isStandaloneCodeOrSqlText } from "../docxClassifier";
import { extractSafeTypoPatchFromWarning, hasHighConfidenceTypoEvidence, isLatinAcademicTermForEnglishDoc, isSafeMechanicalNumberingFix, isSafeTextPatch, type AiBlueprintRole, type AiDocumentAnalysis, type AiParagraphItalicDecision, type AiTextPatch } from "../aiAnalyzerTypes";
import { findForeignSpans, type HybridForeignOptions, isIndonesianText, isParagraphPredominantlyEnglish, sanitizeAiItalicCandidate } from "../foreignDetector";
import {
  R_NS,
  BIB_HEADING_RE,
  DAFTAR_LAMPIRAN_ITEM_RE,
  FRONT_MATTER_HEADING_RE,
  getOriginalShortHeadingLevel,
  hasTextboxContent,
  isBabProseOutlineText,
  isMandatoryChapterBreakHeading,
  isProtectedTopHeadingText,
  hasPrecedingManualOrSectionBreak,
  isAllCapsInstitutionOrTitle,
  type ProcessingMode,
  COMPACT_SHEET_HEADING_RE,
} from "./sharedHelpers";

export const FOREIGN_BOILERPLATE_ZONE_START_RE =
  /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+)?)?|KATA\s+PENGANTAR|UCAPAN\s+TERIMA\s+KASIH|MOTTO(?:\s+(?:DAN|&)\s+PERSEMBAHAN)?|PERSEMBAHAN|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|PUSTAKA)|TABLE\s+OF\s+CONTENTS|REFERENCES|WORKS\s+CITED|BIBLIOGRAPHY)\b/i;

export const FOREIGN_BODY_RESUME_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|INTISARI|ABSTRACT|ABSTRAK|SYSTEM\s+REQUEST|TINJAUAN\s+PUSTAKA|METODOLOGI|HASIL\s+DAN\s+PEMBAHASAN|PEMBAHASAN|KESIMPULAN|PENUTUP|LAMPIRAN\b)/i;

export function isForeignTermBlockRoleEligible(blk: ClassifiedBlock): boolean {
  return (
    blk.role === "body" ||
    blk.role === "list" ||
    blk.role === "caption" ||
    blk.role === "caption-cont" ||
    (blk.role === "abstract-body" && !isParagraphPredominantlyEnglish(blk.text))
  );
}

export function collectForeignEligibleBlocks(
  blocks: ClassifiedBlock[],
  aiSpecialRoleMap?: WeakMap<Element, AiBlueprintRole>,
  aiAnalysis?: AiDocumentAnalysis,
  origParaIndicesMap?: WeakMap<Element, number[]>
): ClassifiedBlock[] {
  const eligible: ClassifiedBlock[] = [];
  let inBoilerplateZone = false;
  const docMap = aiAnalysis?.source === "ai" ? aiAnalysis.documentMap : undefined;

  for (const blk of blocks) {
    if (blk.el.localName !== "p") continue;
    const txt = blk.text.trim();
    if (!txt) continue;

    if (origParaIndicesMap) {
      const origIndices = origParaIndicesMap.get(blk.el) ?? [];
      if (origIndices.length > 0) {
        if (
          (typeof docMap?.bab1StartIndex === "number" &&
            origIndices.includes(docMap.bab1StartIndex)) ||
          (typeof aiAnalysis?.bab1StartIndex === "number" &&
            origIndices.includes(aiAnalysis.bab1StartIndex)) ||
          (typeof docMap?.appendixHeadingIndex === "number" &&
            origIndices.includes(docMap.appendixHeadingIndex))
        ) {
          inBoilerplateZone = false;
        }
        if (docMap) {
          if (
            docMap.coverRange &&
            origIndices.some(
              (idx) => idx >= docMap.coverRange![0] && idx <= docMap.coverRange![1]
            )
          ) {
            continue;
          }
          if (
            docMap.tocRange &&
            origIndices.some(
              (idx) => idx >= docMap.tocRange![0] && idx <= docMap.tocRange![1]
            )
          ) {
            inBoilerplateZone = true;
            continue;
          }
          if (
            docMap.bibliographyHeadingIndex !== null &&
            origIndices.includes(docMap.bibliographyHeadingIndex)
          ) {
            inBoilerplateZone = true;
            continue;
          }
        }
      }
    }

    const specialRole = aiSpecialRoleMap?.get(blk.el);
    if (
      specialRole === "front_matter_title" ||
      specialRole === "front_matter_body" ||
      specialRole === "cover" ||
      specialRole === "toc" ||
      specialRole === "bibliography" ||
      specialRole === "code" ||
      specialRole === "skip" ||
      specialRole === "table_source"
    ) {
      continue;
    }

    if (
      blk.role === "cover" ||
      blk.role === "cover-table" ||
      blk.role === "toc-heading" ||
      blk.role === "toc-entry" ||
      blk.role === "toc" ||
      blk.role === "code" ||
      blk.role === "equation" ||
      blk.role === "bibliography" ||
      blk.role === "signature" ||
      hasParagraphMath(blk.el)
    ) {
      if (blk.role === "toc-heading" || blk.role === "bibliography") {
        inBoilerplateZone = true;
      }
      continue;
    }

    const isStructuralMarker =
      blk.role === "h1" ||
      blk.role === "h2" ||
      blk.role === "abstract-heading" ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(txt);

    if (
      FOREIGN_BOILERPLATE_ZONE_START_RE.test(txt) &&
      (isStructuralMarker || txt.length <= 80)
    ) {
      inBoilerplateZone = true;
      continue;
    }

    if (
      isStructuralMarker &&
      (FOREIGN_BODY_RESUME_RE.test(txt) ||
        (!FOREIGN_BOILERPLATE_ZONE_START_RE.test(txt) &&
          !BIB_HEADING_RE.test(txt)))
    ) {
      inBoilerplateZone = false;
    }

    if (inBoilerplateZone) continue;

    if (isForeignTermBlockRoleEligible(blk)) {
      eligible.push(blk);
    }
  }

  return eligible;
}

export function detectDominantBodyLanguage(
  blocks: ClassifiedBlock[],
  aiAnalysis?: AiDocumentAnalysis
): "id" | "en" | "mixed" {
  const bodySamples: string[] = [];
  for (const b of blocks) {
    if (b.role === "body" || b.role === "list" || b.role === "abstract-body") {
      const t = b.text.trim();
      if (t) bodySamples.push(t);
    }
  }
  const hasIndonesianBody = bodySamples.length > 0 && isIndonesianText(bodySamples);
  const isStrongEnglishBody =
    bodySamples.length >= 2 &&
    isParagraphPredominantlyEnglish(bodySamples.join(" "));
  if (aiAnalysis?.source === "ai") {
    if (aiAnalysis.documentLanguage === "en" && !hasIndonesianBody) return "en";
    if (aiAnalysis.documentLanguage === "mixed") {
      return isStrongEnglishBody && !hasIndonesianBody ? "en" : "mixed";
    }
    if (!hasIndonesianBody && isStrongEnglishBody) {
      return "en";
    }
    return aiAnalysis.documentLanguage;
  }
  return hasIndonesianBody ? "id" : "en";
}

export function shouldCheckForeignTerms(
  rule: FormatRule,
  blocks: ClassifiedBlock[],
  aiAnalysis?: AiDocumentAnalysis,
  mode?: ProcessingMode
): boolean {
  // Mode Standar tidak pernah menjalankan pemiringan kata asing (EYD khusus Mode AI / legacy preset)
  if (mode === "standard") return false;

  const dominantLang = detectDominantBodyLanguage(blocks, aiAnalysis);

  if (aiAnalysis?.source === "ai") {
    if (dominantLang === "en") {
      return aiAnalysis.paragraphDecisions.some((d) =>
        d.italicTerms.some((term) => isLatinAcademicTermForEnglishDoc(term))
      );
    }
    return true;
  }
  if (!rule.italicizeForeignTerms) return false;
  const samples: string[] = [];
  for (const b of blocks) {
    if (
      b.role === "body" ||
      b.role === "list" ||
      b.role === "abstract-body" ||
      b.role === "caption" ||
      b.role === "h1" ||
      b.role === "h2"
    ) {
      if (b.text.trim()) samples.push(b.text);
    }
  }
  return isIndonesianText(samples);
}

export const AI_BLUEPRINT_PROTECTED_ROLES = new Set<BlockRole>([
  "cover",
  "cover-table",
  "layout-table",
  "toc-heading",
  "toc-entry",
  "toc",
  "code",
  "equation",
  "media",
  "hidden-anchor",
  "protected-empty",
  "table",
]);

export function mapAiBlueprintToBlockRole(aiRole: AiBlueprintRole): BlockRole | null {
  switch (aiRole) {
    case "heading1":
    case "front_matter_title":
      return "h1";
    case "heading2":
      return "h2";
    case "heading3":
      return "h3";
    case "heading4":
      return "h4";
    case "front_matter_body":
    case "quote":
    case "body":
      return "body";
    case "list_item":
      return "list";
    case "caption_table":
    case "caption_figure":
    case "table_source":
      return "caption";
    case "bibliography":
      return "bibliography";
    default:
      return null;
  }
}

export function collectAiParagraphDecisionsForElement(
  el: Element,
  origParaIndicesMap: WeakMap<Element, number[]>,
  decisionByIdx: Map<number, AiParagraphItalicDecision>
): AiParagraphItalicDecision | null {
  const origIndices = origParaIndicesMap.get(el) ?? [];
  if (origIndices.length === 1) {
    return decisionByIdx.get(origIndices[0]) ?? null;
  }
  if (origIndices.length === 0) return null;

  const italicTerms: string[] = [];
  const excludeTerms: string[] = [];
  const textPatches: AiTextPatch[] = [];
  for (const idx of origIndices) {
    const dec = decisionByIdx.get(idx);
    if (!dec) continue;
    if (dec.italicTerms.length > 0) italicTerms.push(...dec.italicTerms);
    if (dec.excludeTerms && dec.excludeTerms.length > 0) {
      excludeTerms.push(...dec.excludeTerms);
    }
    if (dec.textPatches && dec.textPatches.length > 0) {
      textPatches.push(...dec.textPatches);
    }
  }
  if (italicTerms.length === 0 && excludeTerms.length === 0 && textPatches.length === 0) {
    return null;
  }
  return {
    index: origIndices[0],
    italicTerms,
    ...(excludeTerms.length > 0 ? { excludeTerms } : {}),
    ...(textPatches.length > 0 ? { textPatches } : {}),
  };
}

/**
 * Menerapkan patch typo / split-word AI secara aman langsung pada node <w:t> terkait,
 * menjaga seluruh <w:rPr>, hyperlink, field, rumus <m:oMath>, gambar, serta penanda footnote/endnote.
 */
export function applyTextPatchesToRuns(
  p: Element,
  patches: AiTextPatch[] | undefined
): number {
  if (!patches || patches.length === 0) return 0;

  const collectSafeTNodes = (): Element[] => {
    const out: Element[] = [];
    for (const r of getParagraphVisibleRuns(p)) {
      if (isHyperlinkRun(r)) continue;
      if (
        findDirectChild(r, "instrText") ||
        findDirectChild(r, "delInstrText") ||
        findDirectChild(r, "fldChar") ||
        findDirectChild(r, "footnoteReference") ||
        findDirectChild(r, "endnoteReference") ||
        findDirectChild(r, "drawing") ||
        findDirectChild(r, "pict") ||
        hasTextboxContent(r)
      ) {
        continue;
      }
      for (const t of findDirectChildren(r, "t")) {
        out.push(t);
      }
    }
    return out;
  };

  let applied = 0;
  for (const patch of patches) {
    const tNodes = collectSafeTNodes();
    if (tNodes.length === 0) break;

    const rawTexts = tNodes.map((t) => t.textContent ?? "");
    const fullText = rawTexts.join("");
    if (!isSafeTextPatch(patch.find, patch.replace, fullText)) continue;

    const matchStart = fullText.indexOf(patch.find);
    if (matchStart < 0) continue;
    const matchEnd = matchStart + patch.find.length;

    const slots: Array<{ nodeIdx: number; ch: string }> = [];
    for (let nIdx = 0; nIdx < rawTexts.length; nIdx++) {
      for (const ch of rawTexts[nIdx]) {
        slots.push({ nodeIdx: nIdx, ch });
      }
    }
    if (slots.length !== fullText.length || matchEnd > slots.length) continue;

    const outBuffers = rawTexts.map(() => "");
    for (let s = 0; s < matchStart; s++) {
      outBuffers[slots[s].nodeIdx] += slots[s].ch;
    }
    const anchorNodeIdx = slots[matchStart].nodeIdx;
    outBuffers[anchorNodeIdx] += patch.replace;
    for (let s = matchEnd; s < slots.length; s++) {
      outBuffers[slots[s].nodeIdx] += slots[s].ch;
    }

    let mutated = false;
    for (let nIdx = 0; nIdx < tNodes.length; nIdx++) {
      if (tNodes[nIdx].textContent !== outBuffers[nIdx]) {
        tNodes[nIdx].textContent = outBuffers[nIdx];
        ensureXmlSpacePreserve(tNodes[nIdx]);
        mutated = true;
      }
    }
    if (mutated) applied++;
  }

  return applied;
}

export function applyMechanicalTextDiffToRuns(p: Element, proposedText: string): boolean {
  const tNodes: Element[] = [];
  for (const r of getParagraphVisibleRuns(p)) {
    if (isHyperlinkRun(r)) continue;
    if (
      findDirectChild(r, "instrText") ||
      findDirectChild(r, "delInstrText") ||
      findDirectChild(r, "fldChar")
    ) {
      continue;
    }
    for (const t of findDirectChildren(r, "t")) {
      tNodes.push(t);
    }
  }
  if (tNodes.length === 0) return false;

  const rawTexts = tNodes.map((t) => t.textContent ?? "");
  const fullRaw = rawTexts.join("");
  const origCore = fullRaw.replace(/\s+/g, " ").trim();
  const fixCore = proposedText.replace(/\s+/g, " ").trim();
  if (!isSafeMechanicalNumberingFix(origCore, fixCore)) return false;

  const trimmedRaw = fullRaw.trim();
  const leadLen = fullRaw.length - fullRaw.trimStart().length;
  const trailLen = fullRaw.length - fullRaw.trimEnd().length;
  const coreEnd = fullRaw.length - trailLen;

  const nodeSlots: Array<{ nodeIdx: number; ch: string }> = [];
  for (let nIdx = 0; nIdx < rawTexts.length; nIdx++) {
    for (const ch of rawTexts[nIdx]) {
      nodeSlots.push({ nodeIdx: nIdx, ch });
    }
  }

  const coreSlots = nodeSlots.slice(leadLen, coreEnd);
  if (coreSlots.map((s) => s.ch).join("") !== trimmedRaw) return false;

  const outBuffers: string[] = rawTexts.map((_, idx) =>
    idx === 0 ? fullRaw.slice(0, leadLen) : ""
  );

  let i = 0;
  let j = 0;
  while (i < trimmedRaw.length || j < fixCore.length) {
    if (
      i < trimmedRaw.length &&
      j < fixCore.length &&
      trimmedRaw[i] === fixCore[j]
    ) {
      outBuffers[coreSlots[i].nodeIdx] += trimmedRaw[i];
      i++;
      j++;
    } else if (
      j < fixCore.length &&
      (fixCore[j] === " " || fixCore[j] === ".") &&
      (i >= trimmedRaw.length || trimmedRaw[i] !== fixCore[j])
    ) {
      const targetNodeIdx =
        i > 0
          ? coreSlots[i - 1].nodeIdx
          : coreSlots.length > 0
            ? coreSlots[0].nodeIdx
            : 0;
      outBuffers[targetNodeIdx] += fixCore[j];
      j++;
    } else if (
      i < trimmedRaw.length &&
      (trimmedRaw[i] === " " || trimmedRaw[i] === ".")
    ) {
      i++;
    } else {
      return false;
    }
  }

  if (trailLen > 0) {
    outBuffers[outBuffers.length - 1] += fullRaw.slice(coreEnd);
  }

  let changed = false;
  for (let nIdx = 0; nIdx < tNodes.length; nIdx++) {
    if (tNodes[nIdx].textContent !== outBuffers[nIdx]) {
      tNodes[nIdx].textContent = outBuffers[nIdx];
      changed = true;
    }
  }
  return changed;
}

export const BAB_ROMAN_NUMERALS: ReadonlyArray<[number, string]> = [
  [10, "X"],
  [9, "IX"],
  [5, "V"],
  [4, "IV"],
  [1, "I"],
];

const BAB_ROMAN_VALUE_MAP = new Map<string, number>(
  BAB_ROMAN_NUMERALS.length
    ? [
        ["I", 1],
        ["II", 2],
        ["III", 3],
        ["IV", 4],
        ["V", 5],
        ["VI", 6],
        ["VII", 7],
        ["VIII", 8],
        ["IX", 9],
        ["X", 10],
        ["XI", 11],
        ["XII", 12],
        ["XIII", 13],
        ["XIV", 14],
        ["XV", 15],
        ["XVI", 16],
        ["XVII", 17],
        ["XVIII", 18],
        ["XIX", 19],
        ["XX", 20],
      ]
    : []
);

export function integerToUpperRoman(num: number): string {
  if (!Number.isInteger(num) || num < 1 || num > 20) return "";
  let remaining = num;
  let out = "";
  for (const [val, sym] of BAB_ROMAN_NUMERALS) {
    while (remaining >= val) {
      out += sym;
      remaining -= val;
    }
  }
  return out;
}

export const ARABIC_BAB_REF_RE =
  /\b(bab)([ \u00A0]+)(0?[1-9]|1\d|20)(?!\.\d)\b(?:([ \u00A0]*[-\u2013\u2014][ \u00A0]*)(0?[1-9]|1\d|20)(?!\.\d)\b)?(?![ \u00A0]*[-\u2013\u2014][ \u00A0]*\d)/gi;

export const ROMAN_BAB_REF_RE =
  /\b([Bb][Aa][Bb])([ \u00A0]+)(XIX|XVIII|XVII|XVI|XV|XIV|XIII|XII|XI|XX|IX|VIII|VII|VI|IV|III|II|X|V|I)(?!\.\d|\w)(?:([ \u00A0]*[-\u2013\u2014][ \u00A0]*)(XIX|XVIII|XVII|XVI|XV|XIV|XIII|XII|XI|XX|IX|VIII|VII|VI|IV|III|II|X|V|I)(?!\.\d|\w))?/g;

export function isMonospaceOrMathRun(
  r: Element,
  styleCtx?: ResolvedStyleContext
): boolean {
  const rPr = findDirectChild(r, "rPr");
  const rf = rPr ? findDirectChild(rPr, "rFonts") : null;
  const rStyleVal = getWAttr(rPr ? findDirectChild(rPr, "rStyle") : null, "val") ?? undefined;
  const resolvedFont =
    rStyleVal && styleCtx ? resolveStyleProp(styleCtx, rStyleVal, "font") : undefined;
  const fontName = (
    getWAttr(rf, "ascii") ??
    getWAttr(rf, "hAnsi") ??
    getWAttr(rf, "cs") ??
    resolvedFont ??
    ""
  ).trim();
  if (!fontName) return false;
  return fontName.toLowerCase() === "cambria math" || MONOSPACE_FONT_RE.test(fontName);
}

export function isExternalHyperlinkRun(r: Element): boolean {
  if (!isHyperlinkRun(r)) return false;
  let curr: Node | null = r.parentNode;
  while (curr && curr.nodeType === 1) {
    const el = curr as Element;
    if (el.localName === "hyperlink") {
      const hasAnchor = Boolean(getWAttr(el, "anchor"));
      const hasRelId = Boolean(el.getAttributeNS(R_NS, "id") ?? el.getAttribute("r:id"));
      return !hasAnchor && hasRelId;
    }
    if (el.localName === "p") break;
    curr = el.parentNode;
  }
  return true;
}

function replaceBabNumeralsInRuns(
  p: Element,
  targetNumeral: "roman" | "arabic",
  options?: {
    allowHyperlink?: boolean;
    enforceUppercaseBab?: boolean;
    styleCtx?: ResolvedStyleContext;
  }
): boolean {
  const segments: Element[][] = [];
  let currentSeg: Element[] = [];
  const flushSegment = () => {
    if (currentSeg.length > 0) {
      segments.push(currentSeg);
      currentSeg = [];
    }
  };

  for (const r of getParagraphVisibleRuns(p)) {
    if (
      findDirectChild(r, "instrText") ||
      findDirectChild(r, "delInstrText") ||
      findDirectChild(r, "fldChar") ||
      findDirectChild(r, "footnoteReference") ||
      findDirectChild(r, "endnoteReference") ||
      isMonospaceOrMathRun(r, options?.styleCtx) ||
      (!options?.allowHyperlink && isExternalHyperlinkRun(r))
    ) {
      flushSegment();
      continue;
    }

    for (let i = 0; i < r.childNodes.length; i++) {
      const child = r.childNodes[i];
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      if (el.namespaceURI !== W_NS) continue;
      if (el.localName === "tab" || el.localName === "br" || el.localName === "cr") {
        flushSegment();
        continue;
      }
      if (el.localName === "t") {
        currentSeg.push(el);
      }
    }
  }
  flushSegment();

  const refRe = targetNumeral === "roman" ? ARABIC_BAB_REF_RE : ROMAN_BAB_REF_RE;
  const convertToken = (raw: string): string =>
    targetNumeral === "roman"
      ? integerToUpperRoman(Number(raw))
      : String(BAB_ROMAN_VALUE_MAP.get(raw) ?? "");

  let changed = false;
  for (const tNodes of segments) {
    if (tNodes.length === 0) continue;
    const rawTexts = tNodes.map((t) => t.textContent ?? "");
    const segText = rawTexts.join("");
    if (!/\bbab\b/i.test(segText)) continue;

    refRe.lastIndex = 0;
    const replacements: Array<{
      babStart: number;
      babEnd: number;
      d1Start: number;
      d1End: number;
      out1: string;
      d2Start?: number;
      d2End?: number;
      out2?: string;
    }> = [];

    let m: RegExpExecArray | null;
    while ((m = refRe.exec(segText)) !== null) {
      const babWord = m[1];
      const gap = m[2];
      const num1Str = m[3];
      const out1 = convertToken(num1Str);
      if (!out1) continue;

      const babStart = m.index;
      const babEnd = babStart + babWord.length;
      const d1Start = babEnd + gap.length;
      const d1End = d1Start + num1Str.length;

      const dashStr = m[4];
      const num2Str = m[5];
      if (dashStr !== undefined && num2Str !== undefined) {
        const out2 = convertToken(num2Str);
        if (!out2) continue;
        const d2Start = d1End + dashStr.length;
        const d2End = d2Start + num2Str.length;
        replacements.push({ babStart, babEnd, d1Start, d1End, out1, d2Start, d2End, out2 });
      } else {
        replacements.push({ babStart, babEnd, d1Start, d1End, out1 });
      }
    }

    if (replacements.length === 0) continue;

    const slots: Array<{ nodeIdx: number; ch: string }> = [];
    for (let nIdx = 0; nIdx < rawTexts.length; nIdx++) {
      const txt = rawTexts[nIdx];
      for (let cIdx = 0; cIdx < txt.length; cIdx++) {
        slots.push({ nodeIdx: nIdx, ch: txt[cIdx] });
      }
    }
    if (slots.length !== segText.length) continue;

    const outBuffers = rawTexts.map(() => "");
    let rIdx = 0;
    let rep = replacements[0] ?? null;

    for (let i = 0; i < slots.length; i++) {
      while (rep && i >= (rep.d2End ?? rep.d1End)) {
        rIdx++;
        rep = replacements[rIdx] ?? null;
      }
      if (rep) {
        if (i === rep.d1Start) {
          outBuffers[slots[i].nodeIdx] += rep.out1;
          continue;
        }
        if (i > rep.d1Start && i < rep.d1End) {
          continue;
        }
        if (rep.d2Start !== undefined && rep.d2End !== undefined && rep.out2) {
          if (i === rep.d2Start) {
            outBuffers[slots[i].nodeIdx] += rep.out2;
            continue;
          }
          if (i > rep.d2Start && i < rep.d2End) {
            continue;
          }
        }
        if (options?.enforceUppercaseBab && i >= rep.babStart && i < rep.babEnd) {
          outBuffers[slots[i].nodeIdx] += slots[i].ch.toUpperCase();
          continue;
        }
      }
      outBuffers[slots[i].nodeIdx] += slots[i].ch;
    }

    for (let nIdx = 0; nIdx < tNodes.length; nIdx++) {
      if (tNodes[nIdx].textContent !== outBuffers[nIdx]) {
        tNodes[nIdx].textContent = outBuffers[nIdx];
        if (outBuffers[nIdx].length > 0) {
          ensureXmlSpacePreserve(tNodes[nIdx]);
        }
        changed = true;
      }
    }
  }

  return changed;
}

export function normalizeArabicBabToRomanInRuns(
  p: Element,
  options?: {
    allowHyperlink?: boolean;
    enforceUppercaseBab?: boolean;
    styleCtx?: ResolvedStyleContext;
  }
): boolean {
  return replaceBabNumeralsInRuns(p, "roman", options);
}

export function normalizeRomanBabToArabicInRuns(
  p: Element,
  options?: {
    allowHyperlink?: boolean;
    enforceUppercaseBab?: boolean;
    styleCtx?: ResolvedStyleContext;
  }
): boolean {
  return replaceBabNumeralsInRuns(p, "arabic", options);
}

export function normalizeArabicBabToRomanInTable(
  tbl: Element,
  styleCtx: ResolvedStyleContext,
  targetNumeral: "roman" | "arabic" = "roman"
): boolean {
  let changed = false;
  const ps = tbl.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    const cp = ps[i];
    const cpPPr = findDirectChild(cp, "pPr");
    const cpStyleVal =
      getWAttr(cpPPr ? findDirectChild(cpPPr, "pStyle") : null, "val") ?? "";
    if (getParagraphDominantMonospaceFont(cp, cpPPr, cpStyleVal, styleCtx) !== null) {
      continue;
    }
    if (
      replaceBabNumeralsInRuns(cp, targetNumeral, {
        allowHyperlink: true,
        styleCtx,
      })
    ) {
      changed = true;
    }
  }
  return changed;
}

export function cleanStrayBodyPunctuationInRuns(p: Element): boolean {
  let changed = false;
  let prevEndedWithSingleDot = false;
  let prevDotPrecededByAlphaNum = false;
  const visibleTNodes: Element[] = [];

  for (const r of getParagraphVisibleRuns(p)) {
    if (isHyperlinkRun(r)) {
      prevEndedWithSingleDot = false;
      prevDotPrecededByAlphaNum = false;
      continue;
    }
    if (
      findDirectChild(r, "instrText") ||
      findDirectChild(r, "delInstrText") ||
      findDirectChild(r, "fldChar")
    ) {
      prevEndedWithSingleDot = false;
      prevDotPrecededByAlphaNum = false;
      continue;
    }
    for (const t of findDirectChildren(r, "t")) {
      visibleTNodes.push(t);
    }
  }

  for (const tEl of visibleTNodes) {
    let val = tEl.textContent ?? "";
    if (!val) continue;

    if (prevEndedWithSingleDot && /^\s*\.(?![.*/\\])/.test(val)) {
      const charAfterCrossDot = val.replace(/^\s*\./, "")[0] ?? "";
      if (!(prevDotPrecededByAlphaNum && /[0-9a-zA-Z*]/.test(charAfterCrossDot))) {
        const nextVal = val.replace(/^\s*\.(?![.*/\\])/, "");
        if (nextVal !== val) {
          val = nextVal;
          changed = true;
        }
      }
    }

    const cleaned = val
      .replace(/(?<!\.)\.\s+\.(?!\.)/g, (m, offset: number, str: string) => {
        const chBefore = offset > 0 ? str[offset - 1] : "";
        const chAfter = offset + m.length < str.length ? str[offset + m.length] : "";
        if (chBefore === "." || chAfter === ".") return m;
        if (/[0-9a-zA-Z]/.test(chBefore) && /[0-9a-zA-Z*]/.test(chAfter)) return m;
        return ".";
      })
      .replace(/(?<!\.)\.\.(?!\.)/g, (m, offset: number, str: string) => {
        const chBefore = offset > 0 ? str[offset - 1] : "";
        const chAfter = offset + 2 < str.length ? str[offset + 2] : "";
        // Lindungi notasi kardinalitas/rentang (0..N, 1..N, 0..1, 1..*, a..z) dan path relatif (../, ..\)
        if (
          (/[0-9a-zA-Z]/.test(chBefore) && /[0-9a-zA-Z*]/.test(chAfter)) ||
          chAfter === "/" ||
          chAfter === "\\"
        ) {
          return m;
        }
        return ".";
      })
      .replace(/ {2,}/g, " ");
    if (cleaned !== val) {
      val = cleaned;
      changed = true;
    }
    tEl.textContent = val;
    const trimmedRight = val.trimEnd();
    prevEndedWithSingleDot = /(?<!\.)\.$/.test(trimmedRight);
    prevDotPrecededByAlphaNum =
      prevEndedWithSingleDot &&
      trimmedRight.length >= 2 &&
      /[0-9a-zA-Z]/.test(trimmedRight[trimmedRight.length - 2]);
  }

  return changed;
}

export const AI_MUTABLE_SOURCE_ROLES = new Set<BlockRole>([
  "body",
  "list",
  "h1",
  "h2",
  "h3",
  "caption",
]);

export const AI_ROLE_PROTECTED_TEXT_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|DAFTAR\s+(?:PUSTAKA|ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS|LEMBAR\s+(?:PENGESAHAN|PERSETUJUAN)|HALAMAN\s+(?:PENGESAHAN|PERSETUJUAN)|KATA\s+PENGANTAR|ABSTRAK\b|ABSTRACT\b)/i;

export function applyAiBlueprintDirectives(
  blocks: ClassifiedBlock[],
  origParaIndicesMap: WeakMap<Element, number[]>,
  aiAnalysis: AiDocumentAnalysis,
  aiSpecialRoleMap: WeakMap<Element, AiBlueprintRole>,
  aiDecisionByEl: WeakMap<Element, AiParagraphItalicDecision>,
  options?: { editorialOnly?: boolean }
): number {
  if (aiAnalysis.source !== "ai") return 0;
  const editorialOnly = Boolean(options?.editorialOnly);

  const decisionByIdx = new Map<number, AiParagraphItalicDecision>();
  for (const d of aiAnalysis.paragraphDecisions) {
    decisionByIdx.set(d.index, d);
  }
  const suggestionByIdx = new Map<number, (typeof aiAnalysis.roleSuggestions)[number]>();
  if (aiAnalysis.documentLanguage !== "en") {
    for (const s of aiAnalysis.roleSuggestions) {
      if (s.confidence === "high") suggestionByIdx.set(s.index, s);
    }
  }

  let headingStructureCount = 0;
  let inBibliographyZone = false;
  let inDaftarLampiranZone = false;
  let inCompactSheet = false;
  const docMap = aiAnalysis.documentMap;
  const chapterIndexSet = new Set(docMap?.chapterIndices ?? []);
  const inOrigRange = (range: [number, number] | null | undefined, indices: number[]) =>
    Boolean(range && indices.some((idx) => idx >= range[0] && idx <= range[1]));
  const matchesOrigIndex = (targetIdx: number | null | undefined, indices: number[]) =>
    typeof targetIdx === "number" && indices.includes(targetIdx);

  for (const blk of blocks) {
    if (blk.el.localName === "tbl") {
      inDaftarLampiranZone = false;
      continue;
    }
    if (blk.el.localName !== "p") continue;

    const trimmed = blk.text.trim();
    const origIndices = origParaIndicesMap.get(blk.el) ?? [];
    const hasProtectedMedia =
      hasParagraphDrawing(blk.el) ||
      hasParagraphMath(blk.el) ||
      hasTextboxContent(blk.el);

    if (hasProtectedMedia || blk.role === "media" || blk.precededBySectionBreak || blk.hasPageBreak) {
      inDaftarLampiranZone = false;
    }
    if (/^DAFTAR\s+LAMPIRAN\b/i.test(trimmed)) {
      inDaftarLampiranZone = true;
    }

    if (
      blk.role === "code" ||
      blk.role === "equation" ||
      blk.role === "toc-entry" ||
      isStandaloneCodeOrSqlText(trimmed) ||
      hasParagraphMath(blk.el) ||
      /^TOC\d*$/i.test(blk.pStyleVal)
    ) {
      continue;
    }

    const dec = collectAiParagraphDecisionsForElement(
      blk.el,
      origParaIndicesMap,
      decisionByIdx
    );
    if (dec) aiDecisionByEl.set(blk.el, dec);

    if (inDaftarLampiranZone && !/^DAFTAR\s+LAMPIRAN\b/i.test(trimmed)) {
      if (
        DAFTAR_LAMPIRAN_ITEM_RE.test(trimmed) &&
        (blk.role === "list" || blk.role === "body")
      ) {
        if (dec) {
          if (!editorialOnly) {
            dec.role = blk.role === "list" ? "list_item" : "toc";
          }
          dec.pageBreakBefore = false;
        }
        continue;
      }
      if (trimmed) {
        inDaftarLampiranZone = false;
      }
    }

    if (
      !hasProtectedMedia &&
      trimmed &&
      inOrigRange(docMap?.coverRange, origIndices) &&
      !dec?.role
    ) {
      aiSpecialRoleMap.set(blk.el, "cover");
      if (!editorialOnly) {
        if (blk.role !== "cover" && blk.role !== "cover-table") {
          blk.role = "cover";
        }
        headingStructureCount++;
      }
      continue;
    }

    if (
      !hasProtectedMedia &&
      trimmed &&
      inOrigRange(docMap?.tocRange, origIndices) &&
      !dec?.role
    ) {
      if (
        blk.role === "toc-heading" ||
        /^(?:DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS|LIST\s+OF\s+(?:TABLES|FIGURES))\b/i.test(
          trimmed
        )
      ) {
        if (!editorialOnly) {
          blk.role = "toc-heading";
          headingStructureCount++;
        }
        aiSpecialRoleMap.set(blk.el, "front_matter_title");
      } else if (
        blk.role !== "toc" &&
        !/^TOC\d*$/i.test(blk.pStyleVal)
      ) {
        aiSpecialRoleMap.set(blk.el, "toc");
        if (!editorialOnly) {
          blk.role = "toc";
          headingStructureCount++;
        }
      }
      continue;
    }

    const isBibHeadingParagraph =
      BIB_HEADING_RE.test(trimmed) ||
      matchesOrigIndex(docMap?.bibliographyHeadingIndex, origIndices);
    const exitsBibToPostSection =
      /^LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?\b/i.test(trimmed) ||
      /^APPENDIX\b/i.test(trimmed) ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(trimmed) ||
      /^(?:BIOGRAFI\s+PENULIS|RIWAYAT\s+HIDUP|AUTHOR\s+BIOGRAPHY)\b/i.test(trimmed) ||
      matchesOrigIndex(docMap?.appendixHeadingIndex, origIndices);

    if (exitsBibToPostSection) {
      inBibliographyZone = false;
    }

    const origApplyHeadingLevel =
      !inBibliographyZone && !isBibHeadingParagraph
        ? getOriginalShortHeadingLevel(blk, trimmed)
        : 0;
    const isTocOrCoverRole =
      blk.role === "toc" ||
      /^TOC\d*$/i.test(blk.pStyleVal) ||
      blk.role === "hidden-anchor" ||
      blk.role === "cover" ||
      blk.role === "cover-table";
    const isCompactStartApply =
      !isTocOrCoverRole &&
      COMPACT_SHEET_HEADING_RE.test(trimmed) &&
      trimmed.length <= 80;
    if (isCompactStartApply) {
      inCompactSheet = true;
    } else if (
      (isProtectedTopHeadingText(trimmed) && trimmed.length <= 120) ||
      origApplyHeadingLevel > 0 ||
      FRONT_MATTER_HEADING_RE.test(trimmed) ||
      isBibHeadingParagraph ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(trimmed) ||
      /^LAMPIRAN\b/i.test(trimmed)
    ) {
      inCompactSheet = false;
    }

    if (
      blk.role === "toc" ||
      /^TOC\d*$/i.test(blk.pStyleVal) ||
      blk.role === "hidden-anchor" ||
      blk.role === "cover" ||
      blk.role === "cover-table" ||
      (AI_BLUEPRINT_PROTECTED_ROLES.has(blk.role) &&
        !isProtectedTopHeadingText(trimmed) &&
        origApplyHeadingLevel === 0) ||
      hasProtectedMedia
    ) {
      continue;
    }

    if (!trimmed || TEMPLATE_NOTE_RE.test(trimmed) || TEMPLATE_PLACEHOLDER_RE.test(trimmed)) {
      if (isBibHeadingParagraph) inBibliographyZone = true;
      continue;
    }

    // Di dalam zona Daftar Pustaka (strictly setelah heading DAFTAR PUSTAKA dan sebelum LAMPIRAN/BIOGRAFI),
    // JANGAN pernah mempromosikan sub-label atau item ber-style Reference ke Heading1.
    if (inBibliographyZone && !isBibHeadingParagraph) {
      if (!editorialOnly && blk.role !== "bibliography") {
        blk.role = "bibliography";
      }
      continue;
    }

    const inDocMapChapter =
      !inBibliographyZone &&
      origIndices.some((idx) => chapterIndexSet.has(idx)) &&
      trimmed.length <= 140;
    const isDocMapBibHeading =
      isBibHeadingParagraph ||
      matchesOrigIndex(docMap?.bibliographyHeadingIndex, origIndices);
    const isDocMapAppendixHeading = matchesOrigIndex(
      docMap?.appendixHeadingIndex,
      origIndices
    );
    const isDocMapBab1 = matchesOrigIndex(docMap?.bab1StartIndex, origIndices);
    const inDocMapFrontMatter = inOrigRange(docMap?.frontMatterRange, origIndices);
    const hasDocMapHeadingSignal =
      inDocMapChapter ||
      isDocMapBibHeading ||
      isDocMapAppendixHeading ||
      isDocMapBab1 ||
      (inDocMapFrontMatter && FRONT_MATTER_HEADING_RE.test(trimmed));

    const isBabProse = isBabProseOutlineText(trimmed);

    if (
      !isBabProse &&
      ((isProtectedTopHeadingText(trimmed) && trimmed.length <= 120) ||
        origApplyHeadingLevel > 0 ||
        hasDocMapHeadingSignal)
    ) {
      const targetRole: BlockRole =
        isProtectedTopHeadingText(trimmed) ||
        origApplyHeadingLevel === 1 ||
        inDocMapChapter ||
        isDocMapBibHeading ||
        isDocMapAppendixHeading ||
        isDocMapBab1 ||
        (inDocMapFrontMatter && FRONT_MATTER_HEADING_RE.test(trimmed))
          ? blk.role === "toc-heading"
            ? "toc-heading"
            : "h1"
          : origApplyHeadingLevel === 2
            ? "h2"
            : "h3";
      if (!editorialOnly) {
        if (blk.role !== targetRole) {
          blk.role = targetRole;
          headingStructureCount++;
        } else if (
          (dec?.role && dec.role !== "body" && dec.role !== "skip") ||
          hasDocMapHeadingSignal ||
          origApplyHeadingLevel > 0
        ) {
          headingStructureCount++;
        }
      }
      if (
        targetRole === "h1" &&
        (FRONT_MATTER_HEADING_RE.test(trimmed) ||
          (!isBibHeadingParagraph &&
            !/^LAMPIRAN\b/i.test(trimmed) &&
            !/^APPENDIX\b/i.test(trimmed) &&
            !/^BAB\s+/i.test(trimmed) &&
            (inDocMapFrontMatter ||
              (origApplyHeadingLevel === 1 &&
                typeof docMap?.bab1StartIndex === "number" &&
                origIndices.some((idx) => idx < docMap.bab1StartIndex!))))) &&
        !isBibHeadingParagraph &&
        !/^LAMPIRAN\b/i.test(trimmed)
      ) {
        aiSpecialRoleMap.set(blk.el, "front_matter_title");
      }
      if (isBibHeadingParagraph) {
        inBibliographyZone = true;
      }
      continue;
    }

    const hasListNumPr =
      blk.role === "list" &&
      getActiveNumPrInfo(findDirectChild(blk.el, "pPr")) !== null;

    if (dec?.role) {
      if (dec.role === "skip") {
        if (!hasListNumPr) aiSpecialRoleMap.set(blk.el, "skip");
        continue;
      }
      if (dec.role === "cover" || dec.role === "toc" || dec.role === "code") {
        if (trimmed.length <= 140 && (!hasListNumPr || dec.role === "code")) {
          aiSpecialRoleMap.set(blk.el, dec.role);
          if (!editorialOnly) headingStructureCount++;
        }
        continue;
      }

      const mapped = mapAiBlueprintToBlockRole(dec.role);
      if (hasListNumPr && mapped === "body") {
        continue;
      }
      const prevRole = blk.role;
      const isHeadingTarget =
        dec.role === "heading1" ||
        dec.role === "heading2" ||
        dec.role === "heading3" ||
        dec.role === "heading4" ||
        dec.role === "front_matter_title";
      const isCaptionOrSourceTarget =
        dec.role === "caption_table" ||
        dec.role === "caption_figure" ||
        dec.role === "table_source";
      const isSignatureOrCompactProtected =
        prevRole === "signature" || (inCompactSheet && !isCompactStartApply);

      if (
        isSignatureOrCompactProtected &&
        (isHeadingTarget || isCaptionOrSourceTarget)
      ) {
        dec.pageBreakBefore = false;
        dec.role = "front_matter_body";
        continue;
      }

      if (
        isCaptionOrSourceTarget &&
        isAllCapsInstitutionOrTitle(trimmed, blk.hasSoftBreak)
      ) {
        dec.role = inCompactSheet ? "front_matter_body" : "body";
        continue;
      }

      const isBlockedHeadingPromotion =
        isHeadingTarget &&
        (isBabProse || (inDaftarLampiranZone && DAFTAR_LAMPIRAN_ITEM_RE.test(trimmed)));
      if (isBlockedHeadingPromotion) {
        dec.pageBreakBefore = false;
        dec.role = hasListNumPr || blk.role === "list" ? "list_item" : "body";
        continue;
      }

      const isSafeHeadingLen =
        !isHeadingTarget ||
        (trimmed.length <= 160 && !(trimmed.length > 80 && /\.$/.test(trimmed)));

      if (mapped && isSafeHeadingLen) {
        if (
          dec.role === "front_matter_title" ||
          dec.role === "front_matter_body" ||
          dec.role === "caption_table" ||
          dec.role === "caption_figure" ||
          dec.role === "table_source" ||
          dec.role === "quote"
        ) {
          aiSpecialRoleMap.set(blk.el, dec.role);
        }

        if (!editorialOnly) {
          if (mapped !== prevRole || aiSpecialRoleMap.has(blk.el)) {
            blk.role = mapped;
            blk.text = trimmed;
            headingStructureCount++;
          } else if (
            dec.role !== "body" ||
            (dec.alignment && dec.alignment !== "keep")
          ) {
            headingStructureCount++;
          }
        }
      }
      continue;
    }

    // Dukungan kompatibilitas mundur untuk roleSuggestions
    if (!editorialOnly && origIndices.length === 1 && !hasListNumPr) {
      const suggestion = suggestionByIdx.get(origIndices[0]);
      if (
        suggestion &&
        AI_MUTABLE_SOURCE_ROLES.has(blk.role) &&
        !AI_ROLE_PROTECTED_TEXT_RE.test(trimmed) &&
        !isBabProse &&
        !(inCompactSheet && !isCompactStartApply) &&
        !(suggestion.suggestedRole === "caption" && isAllCapsInstitutionOrTitle(trimmed, blk.hasSoftBreak)) &&
        !(inDaftarLampiranZone && DAFTAR_LAMPIRAN_ITEM_RE.test(trimmed)) &&
        !((suggestion.suggestedRole === "h1" ||
          suggestion.suggestedRole === "h2" ||
          suggestion.suggestedRole === "h3") &&
          (trimmed.length > 160 || (trimmed.length > 80 && /\.$/.test(trimmed))))
      ) {
        if (blk.role !== suggestion.suggestedRole) {
          blk.role = suggestion.suggestedRole;
          headingStructureCount++;
        }
      }
    }
  }

  return headingStructureCount;
}

export function filterVerifiedAiTextPatches(
  patches: AiTextPatch[] | undefined,
  paragraphText: string,
  blockedByRole: boolean
): AiTextPatch[] {
  if (blockedByRole || !patches || patches.length === 0) return [];
  const lengthBudget = Math.max(4, paragraphText.length * 0.25);
  let cumulativeDelta = 0;
  const out: AiTextPatch[] = [];
  for (const patch of patches) {
    if (!isSafeTextPatch(patch.find, patch.replace, paragraphText)) continue;
    const delta = Math.abs(patch.replace.length - patch.find.length);
    const exceedsQuarter =
      delta > lengthBudget ||
      cumulativeDelta + delta > lengthBudget ||
      patch.find.length > lengthBudget;
    if (exceedsQuarter && !hasHighConfidenceTypoEvidence(patch.find, patch.replace)) {
      continue;
    }
    cumulativeDelta += delta;
    out.push(patch);
  }
  return out;
}

function filterVerifiedAiItalicTerms(
  terms: string[] | undefined,
  isEnglishDoc: boolean,
  properNounsLower: Set<string>,
  excludeLower: Set<string>
): string[] {
  if (!terms || terms.length === 0) return [];
  const out: string[] = [];
  const seen = new Set<string>();
  for (const rawTerm of terms) {
    const clean = isEnglishDoc
      ? isLatinAcademicTermForEnglishDoc(rawTerm)
        ? rawTerm.trim()
        : null
      : sanitizeAiItalicCandidate(rawTerm);
    if (!clean) continue;
    const lower = clean.toLowerCase();
    if (properNounsLower.has(lower) || excludeLower.has(lower) || seen.has(lower)) {
      continue;
    }
    seen.add(lower);
    out.push(clean);
  }
  return out;
}

/**
 * Verifikator deterministik pasca-AI: menjaga invarian keras OOXML agar keputusan AI
 * tidak pernah menyebabkan page break ganda, salah tempat sectPr cover, sub-label Daftar Pustaka
 * dipromosikan menjadi Heading1, heading/judul front-matter kehilangan Heading1+centering,
 * perubahan peran blok kode/persamaan/TOC, patch melebihi 25% tanpa bukti typo kuat,
 * maupun pemiringan kata safelist KBBI atau token 2 huruf.
 */
export function verifyAndConstrainAiBlueprint(
  blocks: ClassifiedBlock[],
  origParaIndicesMap: WeakMap<Element, number[]>,
  aiAnalysis: AiDocumentAnalysis,
  rule: FormatRule,
  aiSpecialRoleMap: WeakMap<Element, AiBlueprintRole>,
  aiDecisionByEl: WeakMap<Element, AiParagraphItalicDecision>,
  options?: { editorialOnly?: boolean }
): void {
  if (aiAnalysis.source !== "ai") return;
  const editorialOnly = Boolean(options?.editorialOnly);

  const emptyRemovedSet = new Set<Element>();
  const docMap = aiAnalysis.documentMap;
  const coverRange = docMap?.coverRange ?? null;
  const isEnglishDoc = aiAnalysis.documentLanguage === "en";
  const properNounsLower = new Set(
    (aiAnalysis.detectedProperNouns ?? [])
      .map((n) => n.trim().toLowerCase())
      .filter(Boolean)
  );
  let inCompactSheet = false;
  let inBibliographyZone = false;
  let inDaftarLampiranZone = false;

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const blk = blocks[bIdx];
    if (blk.el.localName === "tbl") {
      inDaftarLampiranZone = false;
      continue;
    }
    if (blk.el.localName !== "p") continue;

    const trimmed = blk.text.trim();
    if (!trimmed) {
      if (blk.precededBySectionBreak || blk.hasPageBreak) {
        inDaftarLampiranZone = false;
      }
      continue;
    }

    const origIndices = origParaIndicesMap.get(blk.el) ?? [];
    const aiDec = aiDecisionByEl.get(blk.el);
    const hasProtectedMedia =
      hasParagraphDrawing(blk.el) ||
      hasParagraphMath(blk.el) ||
      hasTextboxContent(blk.el);
    if (hasProtectedMedia || blk.role === "media" || blk.precededBySectionBreak || blk.hasPageBreak) {
      inDaftarLampiranZone = false;
    }
    if (/^DAFTAR\s+LAMPIRAN\b/i.test(trimmed)) {
      inDaftarLampiranZone = true;
    } else if (inDaftarLampiranZone) {
      const isIndexLampiranItem =
        DAFTAR_LAMPIRAN_ITEM_RE.test(trimmed) &&
        (blk.role === "list" || blk.role === "toc-entry" || blk.role === "body");
      if (isIndexLampiranItem) {
        if (aiDec) {
          aiDec.pageBreakBefore = false;
          if (
            aiDec.role === "heading1" ||
            aiDec.role === "heading2" ||
            aiDec.role === "heading3" ||
            aiDec.role === "front_matter_title"
          ) {
            aiDec.role = blk.role === "list" ? "list_item" : "toc";
            delete aiDec.alignment;
          }
        }
        continue;
      }
      inDaftarLampiranZone = false;
    }

    const isBabProse = isBabProseOutlineText(trimmed);
    if (isBabProse) {
      if (!editorialOnly && (blk.role === "h1" || blk.role === "h2" || blk.role === "h3")) {
        blk.role =
          getActiveNumPrInfo(findDirectChild(blk.el, "pPr")) !== null ? "list" : "body";
      }
      if (aiSpecialRoleMap.get(blk.el) === "front_matter_title") {
        aiSpecialRoleMap.delete(blk.el);
      }
      if (aiDec) {
        aiDec.pageBreakBefore = false;
        if (
          aiDec.role === "heading1" ||
          aiDec.role === "heading2" ||
          aiDec.role === "heading3" ||
          aiDec.role === "front_matter_title"
        ) {
          aiDec.role = blk.role === "list" ? "list_item" : "body";
          delete aiDec.alignment;
        }
      }
    }

    const isImmutableCodeEqOrTocEntry =
      blk.role === "code" ||
      blk.role === "equation" ||
      blk.role === "toc-entry" ||
      isStandaloneCodeOrSqlText(trimmed) ||
      hasParagraphMath(blk.el) ||
      /^TOC\d*$/i.test(blk.pStyleVal);
    if (isImmutableCodeEqOrTocEntry) {
      if (!editorialOnly && blk.role === "body" && isStandaloneCodeOrSqlText(trimmed)) {
        blk.role = "code";
      }
      const curSpecial = aiSpecialRoleMap.get(blk.el);
      if (curSpecial && !(blk.role === "toc" && curSpecial === "toc")) {
        aiSpecialRoleMap.delete(blk.el);
      }
      if (aiDec) {
        if (!editorialOnly) {
          delete aiDec.role;
          aiDec.pageBreakBefore = false;
          delete aiDec.alignment;
          delete aiDec.numberingFix;
        }
        aiDec.textPatches = [];
        aiDec.italicTerms = [];
        aiDec.excludeTerms = [];
      }
      continue;
    }

    const isBibHeadingParagraph =
      BIB_HEADING_RE.test(trimmed) ||
      (docMap?.bibliographyHeadingIndex !== null &&
        docMap?.bibliographyHeadingIndex !== undefined &&
        origIndices.includes(docMap.bibliographyHeadingIndex));
    const exitsBibToPostSection =
      /^LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?\b/i.test(trimmed) ||
      /^APPENDIX\b/i.test(trimmed) ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(trimmed) ||
      /^(?:BIOGRAFI\s+PENULIS|RIWAYAT\s+HIDUP|AUTHOR\s+BIOGRAPHY)\b/i.test(trimmed) ||
      (docMap?.appendixHeadingIndex !== null &&
        docMap?.appendixHeadingIndex !== undefined &&
        origIndices.includes(docMap.appendixHeadingIndex));

    if (exitsBibToPostSection) {
      inBibliographyZone = false;
    }

    const isTocOrCoverRole =
      blk.role === "toc-entry" ||
      blk.role === "toc" ||
      /^TOC\d*$/i.test(blk.pStyleVal) ||
      blk.role === "hidden-anchor" ||
      blk.role === "cover" ||
      blk.role === "cover-table";

    const isCompactStart =
      !isTocOrCoverRole &&
      COMPACT_SHEET_HEADING_RE.test(trimmed) &&
      trimmed.length <= 80;
    const origHeadingLevel =
      !isTocOrCoverRole && !inBibliographyZone && !isBibHeadingParagraph
        ? getOriginalShortHeadingLevel(blk, trimmed)
        : 0;
    const isProtectedHeading =
      !isTocOrCoverRole &&
      ((isProtectedTopHeadingText(trimmed) && trimmed.length <= 120) ||
        origHeadingLevel > 0);

    if (isCompactStart) {
      inCompactSheet = true;
    } else if (
      isProtectedHeading ||
      FRONT_MATTER_HEADING_RE.test(trimmed) ||
      BIB_HEADING_RE.test(trimmed) ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(trimmed) ||
      /^LAMPIRAN\b/i.test(trimmed)
    ) {
      inCompactSheet = false;
    }

    const inCoverDocMap =
      coverRange !== null &&
      origIndices.some((idx) => idx >= coverRange[0] && idx <= coverRange[1]);

    // 0. Zona Daftar Pustaka (setelah heading DAFTAR PUSTAKA/REFERENSI sebelum LAMPIRAN):
    //    Jangan pernah mempromosikan sub-label (PUSTAKA BUKU, PUSTAKA ELEKTRONIK, dll.)
    //    atau item ber-style Reference ke Heading1 maupun memasang pageBreakBefore.
    const isRefStyledPara = /^(?:reference|bibliography|daftar\s*pustaka)/i.test(
      blk.pStyleVal
    );
    const inBibZone =
      (inBibliographyZone || isRefStyledPara) &&
      !isBibHeadingParagraph &&
      !exitsBibToPostSection;

    if (aiDec) {
      const patchBlocked =
        isTocOrCoverRole ||
        inCoverDocMap ||
        blk.role === "bibliography" ||
        inBibZone ||
        hasProtectedMedia ||
        inCompactSheet ||
        blk.role === "media" ||
        blk.role === "table";
      if (aiDec.textPatches && aiDec.textPatches.length > 0) {
        aiDec.textPatches = filterVerifiedAiTextPatches(
          aiDec.textPatches,
          trimmed,
          patchBlocked
        );
      }
      if (aiDec.italicTerms && aiDec.italicTerms.length > 0) {
        if (isTocOrCoverRole || inCoverDocMap || inCompactSheet) {
          aiDec.italicTerms = [];
        } else if (blk.role === "bibliography" || inBibZone) {
          aiDec.italicTerms = aiDec.italicTerms.filter((t) =>
            /^et\s+al\.?$/i.test(t.trim())
          );
        } else {
          const excludeLower = new Set(
            (aiDec.excludeTerms ?? []).map((t) => t.trim().toLowerCase()).filter(Boolean)
          );
          aiDec.italicTerms = filterVerifiedAiItalicTerms(
            aiDec.italicTerms,
            isEnglishDoc,
            properNounsLower,
            excludeLower
          );
        }
      }
    }

    if (inBibZone) {
      inBibliographyZone = true;
      if (!editorialOnly) {
        if (!/^Catatan\s*:/i.test(trimmed)) {
          blk.role = "bibliography";
        }
        aiSpecialRoleMap.delete(blk.el);
        if (aiDec) {
          aiDec.role = "bibliography";
          aiDec.pageBreakBefore = false;
          aiDec.alignment = "left";
        }
      } else {
        aiSpecialRoleMap.set(blk.el, "bibliography");
      }
      continue;
    }

    if (editorialOnly) {
      if (isBibHeadingParagraph) {
        inBibliographyZone = true;
      }
      continue;
    }

    // 1. Cegah double page break, pageBreakBefore pada cover/media/halaman pengesahan
    if (aiDec && aiDec.pageBreakBefore === true) {
      const hasAlreadyBreak =
        blk.precededBySectionBreak ||
        hasPrecedingManualOrSectionBreak(blocks, bIdx, emptyRemovedSet, true);
      if (
        hasAlreadyBreak ||
        blk.role === "cover" ||
        inCoverDocMap ||
        hasProtectedMedia ||
        (inCompactSheet && !isCompactStart)
      ) {
        aiDec.pageBreakBefore = false;
      }
    }

    // 2. Proteksi halaman cover dari promosi ke body/bibliography/h1
    if (
      inCoverDocMap &&
      trimmed.length <= 140 &&
      !isProtectedTopHeadingText(trimmed) &&
      blk.role !== "toc-heading" &&
      blk.role !== "cover-table"
    ) {
      if (blk.role === "bibliography" || blk.role === "h1") {
        blk.role = "cover";
      }
      if (aiSpecialRoleMap.get(blk.el) === "bibliography") {
        aiSpecialRoleMap.set(blk.el, "cover");
      }
    }

    // 3. Pastikan heading utama, judul front-matter, maupun judul pendek ber-style Heading1-3 asli
    //    tetap terjaga dan mematuhi alignment serta aturan page-break dari preset / template aktif.
    if (isProtectedHeading && !(inCompactSheet && !isCompactStart)) {
      const targetRole: BlockRole =
        isProtectedTopHeadingText(trimmed) || origHeadingLevel === 1
          ? blk.role === "toc-heading"
            ? "toc-heading"
            : "h1"
          : origHeadingLevel === 2
            ? "h2"
            : "h3";
      if (
        blk.role === "bibliography" ||
        blk.role === "body" ||
        blk.role === "list" ||
        blk.role === "signature" ||
        (targetRole === "h1" &&
          (blk.role === "h2" || blk.role === "h3" || blk.role === "h4" || blk.role === "caption"))
      ) {
        blk.role = targetRole;
      }
      const isBeforeBab1 =
        typeof (docMap?.bab1StartIndex ?? aiAnalysis.bab1StartIndex) === "number" &&
        origIndices.some(
          (idx) => idx < (docMap?.bab1StartIndex ?? aiAnalysis.bab1StartIndex)!
        );
      const isFrontMatterTitle =
        targetRole === "h1" &&
        !isBibHeadingParagraph &&
        !/^LAMPIRAN\b/i.test(trimmed) &&
        !/^BAB\s+[IVXLCDM0-9]+\b/i.test(trimmed) &&
        (FRONT_MATTER_HEADING_RE.test(trimmed) ||
          blk.role === "toc-heading" ||
          (isBeforeBab1 && origHeadingLevel === 1));

      if (isFrontMatterTitle) {
        aiSpecialRoleMap.set(blk.el, "front_matter_title");
      } else {
        const curSpecial = aiSpecialRoleMap.get(blk.el);
        if (curSpecial === "bibliography" || curSpecial === "body") {
          aiSpecialRoleMap.delete(blk.el);
        }
      }

      const allowFrontCenter =
        rule.headings.h1Center ||
        (Boolean(rule.pageNumbering?.frontMatterRoman) &&
          rule.hasCoverPage !== false &&
          isFrontMatterTitle);

      const isMajorChapterOrAppendix =
        !isBibHeadingParagraph &&
        !isFrontMatterTitle &&
        isMandatoryChapterBreakHeading(trimmed);
      const hasAlreadyBreakForHeading =
        blk.precededBySectionBreak ||
        hasPrecedingManualOrSectionBreak(blocks, bIdx, emptyRemovedSet, true);
      const mandatoryHeadingBreak =
        (isMajorChapterOrAppendix && Boolean(rule.headings.h1PageBreak)) ||
        (isFrontMatterTitle &&
          Boolean(rule.pageNumbering?.frontMatterRoman || rule.headings.h1PageBreak)) ||
        (isBibHeadingParagraph && Boolean(rule.bibliography?.pageBreakBefore));

      if (aiDec) {
        aiDec.role =
          targetRole === "h2"
            ? "heading2"
            : targetRole === "h3"
              ? "heading3"
              : isFrontMatterTitle
                ? "front_matter_title"
                : "heading1";
        aiDec.alignment =
          targetRole === "h1" ? (allowFrontCenter ? "center" : "left") : "left";
        if (mandatoryHeadingBreak && !hasAlreadyBreakForHeading && blk.index > 0) {
          aiDec.pageBreakBefore = true;
        } else if (
          !rule.headings.h1PageBreak &&
          !rule.pageNumbering?.frontMatterRoman &&
          !(isBibHeadingParagraph && rule.bibliography?.pageBreakBefore)
        ) {
          aiDec.pageBreakBefore = false;
        }
      }
      if (isBibHeadingParagraph) {
        inBibliographyZone = true;
      }
      continue;
    }

    if (
      (blk.role === "list" || blk.role === "body") &&
      getActiveNumPrInfo(findDirectChild(blk.el, "pPr")) !== null &&
      !isTocOrCoverRole &&
      !inCoverDocMap &&
      !inCompactSheet &&
      !isProtectedHeading
    ) {
      blk.role = "list";
      if (
        aiSpecialRoleMap.get(blk.el) === "body" ||
        aiSpecialRoleMap.get(blk.el) === "front_matter_body" ||
        aiSpecialRoleMap.get(blk.el) === "quote"
      ) {
        aiSpecialRoleMap.delete(blk.el);
      }
      if (aiDec && aiDec.role === "body") {
        aiDec.role = "list_item";
      }
    }

    // 4. Proteksi baris isi/tanda tangan LEMBAR PENGESAHAN / PERNYATAAN agar tidak dipaksa menjadi H1 atau Caption
    if (
      inCompactSheet &&
      !isCompactStart &&
      (blk.role === "h1" ||
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "caption" ||
        blk.role === "caption-cont")
    ) {
      blk.role = "signature";
      aiSpecialRoleMap.delete(blk.el);
      if (aiDec) {
        aiDec.role = "front_matter_body";
        aiDec.pageBreakBefore = false;
      }
    } else if (
      (blk.role === "caption" || blk.role === "caption-cont") &&
      isAllCapsInstitutionOrTitle(trimmed, blk.hasSoftBreak)
    ) {
      blk.role = inCompactSheet ? "signature" : "body";
      aiSpecialRoleMap.delete(blk.el);
      if (aiDec) {
        aiDec.role = inCompactSheet ? "front_matter_body" : "body";
      }
    }
  }
}

export function buildHybridForeignFinder(
  aiAnalysis: AiDocumentAnalysis | undefined,
  origIndices: number[],
  dominantLanguage: "id" | "en" | "mixed" = "id",
  isCaption = false
): (text: string) => ReturnType<typeof findForeignSpans> {
  if (!aiAnalysis || aiAnalysis.source !== "ai") {
    return (text: string) =>
      findForeignSpans(text, isCaption ? { aiAuthoritative: true } : undefined);
  }

  const decisionMap = new Map<number, AiParagraphItalicDecision>();
  for (const dec of aiAnalysis.paragraphDecisions) {
    decisionMap.set(dec.index, dec);
  }

  const aiItalicTerms: string[] = [];
  const aiExcludeTerms: string[] = [];
  let hasExplicitDecision = false;
  for (const idx of origIndices) {
    const dec = decisionMap.get(idx);
    if (!dec) continue;
    hasExplicitDecision = true;
    if (dec.italicTerms.length > 0) aiItalicTerms.push(...dec.italicTerms);
    if (dec.excludeTerms && dec.excludeTerms.length > 0) {
      aiExcludeTerms.push(...dec.excludeTerms);
    }
  }

  const effectiveItalicTerms =
    dominantLanguage === "en"
      ? aiItalicTerms.filter((term) => isLatinAcademicTermForEnglishDoc(term))
      : aiItalicTerms;

  // Pada paragraf caption (Gambar/Tabel) atau dokumen Inggris, AI bersifat otoritatif penuh.
  // Pada paragraf isi berbahasa Indonesia, lengkapi dengan kamus istilah asing baku yang tidak
  // diblokir aiProperNouns/aiExcludeTerms agar istilah umum seperti "use case", "website",
  // "database", "real-time", "query", atau "usability" tidak terlewat saat re-audit lokal.
  const supplementCuratedTerms = dominantLanguage !== "en" && !isCaption;
  const opts: HybridForeignOptions = {
    aiAuthoritative: dominantLanguage === "en" || hasExplicitDecision || isCaption,
    supplementCuratedTerms,
    aiProperNouns: aiAnalysis.detectedProperNouns,
    aiItalicTerms: effectiveItalicTerms,
    aiExcludeTerms: dominantLanguage === "en" ? [] : aiExcludeTerms,
  };
  return (text: string) => findForeignSpans(text, opts);
}
export interface PromotedTypoWarning {
  warningIdx: number;
  patch: AiTextPatch;
}

export function collectPromotedAiTypoWarnings(
  blocks: ClassifiedBlock[],
  origParaIndicesMap: WeakMap<Element, number[]>,
  aiAnalysis: AiDocumentAnalysis,
  aiSpecialRoleMap: WeakMap<Element, AiBlueprintRole>,
  aiDecisionByEl: WeakMap<Element, AiParagraphItalicDecision>
): Map<Element, PromotedTypoWarning[]> {
  const promotedTypoWarningsByEl = new Map<Element, PromotedTypoWarning[]>();
  const rawWarnings = aiAnalysis.editorialWarnings ?? [];
  if (rawWarnings.length === 0) return promotedTypoWarningsByEl;

  const patchSafeRoles = new Set<BlockRole>([
    "body",
    "list",
    "abstract-body",
    "h1",
    "h2",
    "h3",
    "h4",
    "caption",
  ]);
  const blockByOrigIndex = new Map<number, ClassifiedBlock>();
  for (const blk of blocks) {
    if (blk.el.localName !== "p") continue;
    for (const origIdx of origParaIndicesMap.get(blk.el) ?? []) {
      blockByOrigIndex.set(origIdx, blk);
    }
  }

  for (let wIdx = 0; wIdx < rawWarnings.length; wIdx++) {
    const w = rawWarnings[wIdx];
    if (!w || w.category !== "typo") continue;
    const targetBlk = blockByOrigIndex.get(w.index);
    if (!targetBlk || !patchSafeRoles.has(targetBlk.role)) continue;
    const special = aiSpecialRoleMap.get(targetBlk.el);
    if (
      special === "cover" ||
      special === "toc" ||
      special === "code" ||
      special === "skip" ||
      special === "bibliography"
    ) {
      continue;
    }
    if (
      hasParagraphDrawing(targetBlk.el) ||
      hasParagraphMath(targetBlk.el) ||
      hasTextboxContent(targetBlk.el)
    ) {
      continue;
    }
    const targetText = getParagraphText(targetBlk.el);
    const rawPromotedPatch = extractSafeTypoPatchFromWarning(w, targetText);
    if (!rawPromotedPatch) continue;
    const promotedPatch = filterVerifiedAiTextPatches(
      [rawPromotedPatch],
      targetText.trim(),
      false
    )[0];
    if (!promotedPatch) continue;

    const existingQueue = promotedTypoWarningsByEl.get(targetBlk.el) ?? [];
    const existingDecision = aiDecisionByEl.get(targetBlk.el);
    const dupInDecision = existingDecision?.textPatches?.some(
      (p) => p.find === promotedPatch.find && p.replace === promotedPatch.replace
    );
    const dupInQueue = existingQueue.some(
      (q) =>
        q.patch.find === promotedPatch.find &&
        q.patch.replace === promotedPatch.replace
    );
    if (dupInDecision || dupInQueue) {
      if (dupInDecision) {
        existingQueue.push({ warningIdx: wIdx, patch: promotedPatch });
        promotedTypoWarningsByEl.set(targetBlk.el, existingQueue);
      }
      continue;
    }
    existingQueue.push({ warningIdx: wIdx, patch: promotedPatch });
    promotedTypoWarningsByEl.set(targetBlk.el, existingQueue);
  }
  return promotedTypoWarningsByEl;
}

export function applyHybridForeignItalicPass(
  doc: Document,
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  blocks: ClassifiedBlock[],
  removedSet: Set<Element>,
  origParaIndicesMap: WeakMap<Element, number[]>,
  aiSpecialRoleMap: WeakMap<Element, AiBlueprintRole> | undefined,
  aiAnalysis: AiDocumentAnalysis | undefined,
  mode: ProcessingMode | "legacy" | undefined
): { count: number; terms: string[] } {
  let count = 0;
  const termByLower = new Map<string, string>();
  if (!shouldCheckForeignTerms(rule, blocks, aiAnalysis, mode === "legacy" ? undefined : mode)) {
    return { count: 0, terms: [] };
  }
  const dominantLang = detectDominantBodyLanguage(blocks, aiAnalysis);
  for (const blk of collectForeignEligibleBlocks(
    blocks,
    aiSpecialRoleMap,
    aiAnalysis,
    origParaIndicesMap
  )) {
    if (removedSet.has(blk.el)) continue;
    const origIndices = origParaIndicesMap.get(blk.el) ?? [];
    const finder = buildHybridForeignFinder(
      aiAnalysis,
      origIndices,
      dominantLang,
      blk.role === "caption" || blk.role === "caption-cont"
    );
    count += applyItalicSpansToParagraph(
      doc,
      blk.el,
      blk.pStyleVal,
      styleCtx,
      finder,
      (term) => {
        if (termByLower.size >= 40) return;
        const key = term.toLowerCase();
        if (!termByLower.has(key)) {
          termByLower.set(key, term);
        }
      }
    );
  }
  return { count, terms: Array.from(termByLower.values()) };
}
