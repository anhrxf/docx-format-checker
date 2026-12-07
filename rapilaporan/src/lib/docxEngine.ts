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
  SETTINGS_SEQUENCE,
  STYLE_SEQUENCE,
  TBLPR_SEQUENCE,
  TCPR_SEQUENCE,
  TRPR_SEQUENCE,
  W_NS,
  applyItalicSpansToParagraph,
  applyPrefixItalicFormatting,
  applyRunFormatting,
  cleanSpacesInParagraph,
  clearHeadingStyle,
  clearRunStyleOverrides,
  clearThemeColorAttrs,
  clearThemeFontAttrs,
  cmToTwip,
  computeLineSpacingFromElement,
  ensureXmlSpacePreserve,
  extractParagraphRunTextMap,
  findDirectChild,
  findDirectChildren,
  findUnitalicizedSpansInParagraph,
  getActiveNumPrInfo,
  getOrCreateFirstChild,
  getOrCreateOrderedChild,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasExplicitPageBreak,
  hasLeadingIndentTab,
  hasParagraphDrawing,
  hasParagraphMath,
  hasParagraphTab,
  hasPartialInlineItalic,
  isHiddenTocAnchor,
  isHyperlinkRun,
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
  BlockRole,
  ClassifiedBlock,
  MONOSPACE_FONT_RE,
  TEMPLATE_NOTE_RE,
  TEMPLATE_PLACEHOLDER_RE,
  NumberingLevelSpec,
  classifyDocumentBlocks,
  getParagraphDominantMonospaceFont,
  isManualListText,
  parseNumberingMap,
} from "./docxClassifier";
import {
  extractSafeTypoPatchFromWarning,
  isLatinAcademicTermForEnglishDoc,
  isSafeMechanicalNumberingFix,
  isSafeTextPatch,
  type AiBlueprintRole,
  type AiDocumentAnalysis,
  type AiEditorialWarning,
  type AiParagraphItalicDecision,
  type AiTextPatch,
} from "./aiAnalyzerTypes";
import {
  findForeignSpans,
  type HybridForeignOptions,
  isIndonesianText,
  isParagraphPredominantlyEnglish,
} from "./foreignDetector";

const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

const BAB_ONLY_RE = /^BAB\s+[IVXLCDM0-9]+\s*$/i;
const BIB_HEADING_RE =
  /^(?:(?:\d+|[IVXLCDM]+)\.?\s+)?(DAFTAR PUSTAKA|DAFTAR REFERENSI|REFERENSI|REFERENCES|WORKS CITED|BIBLIOGRAPHY)\s*:?\s*$/i;
const FRONT_MATTER_HEADING_RE =
  /^(?:(?:(?:\d+|[IVXLCDM]+)\.?\s+)?(?:KATA\s+PENGANTAR|PRAKATA|INTISARI|ABSTRAK|ABSTRACT|RINGKASAN|EXECUTIVE\s+SUMMARY|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|DAFTAR\s+(?:ISI|TABEL|GAMBAR|RUMUS|LAMPIRAN|SINGKATAN|SIMBOL|ISTILAH|GLOSARIUM)|TABLE\s+OF\s+CONTENTS|MOTTO(?:\s+HIDUP|\s+PENULIS)?|PERSEMBAHAN|UCAPAN\s+TERIMA\s+KASIH))\s*:?\s*$/i;
const PROTECTED_TOP_LEVEL_HEADING_RE =
  /^(?:(?:(?:\d+|[IVXLCDM]+)\.?\s+)?(?:DAFTAR\s+(?:PUSTAKA|REFERENSI|ISI|TABEL|GAMBAR|RUMUS|LAMPIRAN|SINGKATAN|SIMBOL|ISTILAH)|REFERENSI|BIBLIOGRAPHY|REFERENCES|WORKS\s+CITED|KATA\s+PENGANTAR|PRAKATA|INTISARI|ABSTRAK|ABSTRACT|RINGKASAN|GLOSARIUM|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|MOTTO(?:\s+HIDUP|\s+PENULIS)?|PERSEMBAHAN|UCAPAN\s+TERIMA\s+KASIH|LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?(?:\s*[:.\-–—]\s*[^\n.]{1,80})?)\s*:?\s*$|BAB\s+[IVXLCDM0-9]+(?:\s*[:.\-–—]?\s+[^\n.]{1,80})?\s*\.?\s*$)/i;

function isBibCategorySubLabel(txt: string, isBold = false): boolean {
  const clean = txt.trim();
  if (!clean || clean.length > 90) return false;
  if (/\b(?:19|20)\d{2}\b/.test(clean) || /https?:\/\/|www\.|doi:/i.test(clean)) {
    return false;
  }
  if (/^\[\d+\]\s*/.test(clean) || /^[A-Z][a-z]+,\s+[A-Z]\./.test(clean)) {
    return false;
  }
  if (
    clean === clean.toUpperCase() &&
    /[A-Z]{3,}/.test(clean) &&
    !/[.!?]$/.test(clean)
  ) {
    return true;
  }
  return Boolean(
    isBold &&
      clean.split(/\s+/).length <= 8 &&
      !/[.,;!?]$/.test(clean)
  );
}

function getOriginalShortHeadingLevel(
  blk: ClassifiedBlock,
  trimmed: string
): 0 | 1 | 2 | 3 {
  const m = /^heading\s*([123])$/i.exec(blk.pStyleVal);
  if (!m) return 0;
  const level = Number(m[1]) as 1 | 2 | 3;
  if (!trimmed || trimmed.length > 120) return 0;
  if (
    blk.role === "cover" ||
    blk.role === "cover-table" ||
    blk.role === "toc-entry" ||
    blk.role === "toc" ||
    /^TOC\d*$/i.test(blk.pStyleVal) ||
    blk.role === "hidden-anchor" ||
    blk.role === "empty" ||
    blk.role === "protected-empty"
  ) {
    return 0;
  }
  if (isCoverClosingParagraphText(trimmed)) return 0;
  if (/[.!?]$/.test(trimmed)) return 0;
  if (/^\s*(?:todo|fixme|catatan|note|wip)\s*:/i.test(trimmed)) return 0;
  const words = trimmed.split(/\s+/);
  if (words.length > 16 || (trimmed.match(/,/g) ?? []).length >= 3) return 0;
  return level;
}

function hasTextboxContent(p: Element): boolean {
  const all = p.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === "txbxContent") return true;
  }
  return false;
}

function isProtectedTopHeadingText(txt: string): boolean {
  const clean = txt.trim();
  if (!clean || clean.length > 100) return false;
  if (
    /^(?:lampiran\s+(?:ini|tersebut|yang|berikut|di\s+atas|di\s+bawah)|daftar\s+(?:ini|tersebut|yang)|motto\s+(?:ini|kami|saya|penulis)\b|bab\s+[ivxlcdm0-9]+\s+(?:ini|tersebut|membahas|menjelaskan|berisi|merupakan|menguraikan)\b)/i.test(
      clean
    )
  ) {
    return false;
  }
  return (
    BIB_HEADING_RE.test(clean) ||
    PROTECTED_TOP_LEVEL_HEADING_RE.test(clean) ||
    FRONT_MATTER_HEADING_RE.test(clean)
  );
}

function isCoverClosingParagraphText(txt: string): boolean {
  const clean = txt.trim();
  if (!clean || clean.length > 90) return false;
  if (
    /^(?:BAB\s+|DAFTAR\s+|KATA\s+PENGANTAR|PRAKATA|ABSTRAK|ABSTRACT|LEMBAR\s+|HALAMAN\s+|MOTTO|PERSEMBAHAN|LAMPIRAN|PENDAHULUAN|RINGKASAN|REFERENSI|BIBLIOGRAPHY|REFERENCES)\b/i.test(
      clean
    )
  ) {
    return false;
  }
  if (
    /^(?:tahun\s*(?:ajaran|akademik)?\s*)?(?:19|20)\d{2}(?:\s*[\/–-]\s*(?:19|20)\d{2})?$/i.test(
      clean
    )
  ) {
    return true;
  }
  if (
    /^(?:januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|january|february|march|april|may|june|july|august|september|october|november|december)\s+(?:19|20)\d{2}$/i.test(
      clean
    )
  ) {
    return true;
  }
  if (/^[A-Za-zÀ-ÿ][A-Za-zÀ-ÿ\s.-]{1,38},?\s*(?:19|20)\d{2}$/i.test(clean)) {
    return true;
  }
  if (
    /^(?:program\s+studi|prodi|jurusan|departemen|fakultas|universitas|institut|politeknik|sekolah\s+tinggi|akademi)\b/i.test(
      clean
    )
  ) {
    return true;
  }
  return false;
}

function stripLeadingPageBreakRuns(p: Element): void {
  const toRemove: Element[] = [];
  for (let i = 0; i < p.childNodes.length; i++) {
    const child = p.childNodes[i];
    if (child.nodeType !== 1) continue;
    const childEl = child as Element;
    if (childEl.localName === "pPr") continue;
    if (childEl.localName !== "r") {
      if (
        getParagraphText(childEl).trim().length > 0 ||
        hasParagraphDrawing(childEl) ||
        hasParagraphMath(childEl)
      ) {
        break;
      }
      continue;
    }
    if (hasParagraphDrawing(childEl) || hasParagraphMath(childEl)) {
      break;
    }
    const hasVisibleText = findDirectChildren(childEl, "t").some(
      (t) => (t.textContent ?? "").trim().length > 0
    );
    for (const br of findDirectChildren(childEl, "br")) {
      if (getWAttr(br, "type") === "page") {
        childEl.removeChild(br);
      }
    }
    if (hasVisibleText) {
      break;
    }
    const remainingContent = Array.from(childEl.childNodes).some(
      (n) => n.nodeType === 1 && (n as Element).localName !== "rPr"
    );
    if (!remainingContent) {
      toRemove.push(childEl);
    }
  }
  for (const r of toRemove) {
    if (r.parentNode === p) p.removeChild(r);
  }
}

function hasPrecedingManualOrSectionBreak(
  blocks: ClassifiedBlock[],
  bIdx: number,
  removedSet: Set<Element>,
  includeEmptyManualBreakSpacer: boolean
): boolean {
  const cur = blocks[bIdx];
  if (!cur) return false;
  if (isImmediatelyAfterSectionBreak(blocks, bIdx, removedSet)) return true;
  if (cur.el.localName === "p" && hasInlinePageBreakBeforeText(cur.el)) {
    return true;
  }
  for (let k = bIdx - 1; k >= 0; k--) {
    const prev = blocks[k];
    if (prev.el.localName === "p") {
      const prevPr = findDirectChild(prev.el, "pPr");
      if (prevPr && findDirectChild(prevPr, "sectPr")) return true;
    }
    if (removedSet.has(prev.el)) continue;
    const isEmptyLike =
      prev.role === "empty" ||
      prev.role === "hidden-anchor" ||
      (prev.role === "protected-empty" &&
        !hasParagraphMath(prev.el) &&
        !hasParagraphDrawing(prev.el));
    if (prev.el.localName === "p" && hasExplicitPageBreak(prev.el)) {
      if (!isEmptyLike || includeEmptyManualBreakSpacer) {
        return true;
      }
      continue;
    }
    if (isEmptyLike) {
      continue;
    }
    return false;
  }
  return false;
}

function hasInlinePageBreakBeforeText(p: Element): boolean {
  let sawText = false;
  let found = false;
  const walk = (node: Element) => {
    if (found || sawText) return;
    for (let i = 0; i < node.childNodes.length; i++) {
      const child = node.childNodes[i];
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      const name = el.localName;
      if (name === "pPr" || name === "sectPr" || name === "rPr") continue;
      if (name === "br" && getWAttr(el, "type") === "page") {
        found = true;
        return;
      } else if (name === "t" && (el.textContent ?? "").trim().length > 0) {
        sawText = true;
        return;
      } else {
        walk(el);
        if (found || sawText) return;
      }
    }
  };
  walk(p);
  return found;
}

function syncSectionPaperAndMargins(
  doc: Document,
  sectPr: Element,
  rule: FormatRule,
  targetPaper: { w: number; h: number },
  exactMargins: boolean
): { sectW: number; leftTwip: number; rightTwip: number } {
  const pgSz = getOrCreateOrderedChild(doc, sectPr, "pgSz", SECTPR_SEQUENCE);
  const isLandscape = getWAttr(pgSz, "orient") === "landscape";
  const curW = Number(getWAttr(pgSz, "w") ?? 0);
  const curH = Number(getWAttr(pgSz, "h") ?? 0);
  const wantW = isLandscape ? targetPaper.h : targetPaper.w;
  const wantH = isLandscape ? targetPaper.w : targetPaper.h;
  if (exactMargins || Math.abs(curW - wantW) > 60 || Math.abs(curH - wantH) > 60) {
    setWAttr(pgSz, "w", String(wantW));
    setWAttr(pgSz, "h", String(wantH));
  }

  const pgMar = getOrCreateOrderedChild(doc, sectPr, "pgMar", SECTPR_SEQUENCE);
  const curTop = Number(getWAttr(pgMar, "top") ?? 0);
  const curBottom = Number(getWAttr(pgMar, "bottom") ?? 0);
  const curLeft = Number(getWAttr(pgMar, "left") ?? 0);
  const curRight = Number(getWAttr(pgMar, "right") ?? 0);

  const portraitTop = cmToTwip(rule.marginsCm.top);
  const portraitBottom = cmToTwip(rule.marginsCm.bottom);
  const portraitLeft = cmToTwip(rule.marginsCm.left);
  const portraitRight = cmToTwip(rule.marginsCm.right);

  let appliedLeft = portraitLeft;
  let appliedRight = portraitRight;

  if (isLandscape) {
    // Pertahankan margin landscape yang sudah terrotasi bila valid; jika kosong, rotasikan margin portrait 90 derajat
    const hasValidLandscapeMargins =
      curTop >= 300 &&
      curTop <= 4500 &&
      curBottom >= 300 &&
      curBottom <= 4500 &&
      curLeft >= 300 &&
      curLeft <= 4500 &&
      curRight >= 300 &&
      curRight <= 4500;
    if (hasValidLandscapeMargins) {
      appliedLeft = curLeft;
      appliedRight = curRight;
    } else {
      const rotTop = portraitLeft;
      const rotBottom = portraitRight;
      const rotLeft = portraitBottom;
      const rotRight = portraitTop;
      setWAttr(pgMar, "top", String(rotTop));
      setWAttr(pgMar, "bottom", String(rotBottom));
      setWAttr(pgMar, "left", String(rotLeft));
      setWAttr(pgMar, "right", String(rotRight));
      appliedLeft = rotLeft;
      appliedRight = rotRight;
    }
  } else if (
    exactMargins ||
    Math.abs(curTop - portraitTop) > 60 ||
    Math.abs(curBottom - portraitBottom) > 60 ||
    Math.abs(curLeft - portraitLeft) > 60 ||
    Math.abs(curRight - portraitRight) > 60
  ) {
    setWAttr(pgMar, "top", String(portraitTop));
    setWAttr(pgMar, "bottom", String(portraitBottom));
    setWAttr(pgMar, "left", String(portraitLeft));
    setWAttr(pgMar, "right", String(portraitRight));
  }

  if (getWAttr(pgMar, "header") === null) setWAttr(pgMar, "header", "720");
  if (getWAttr(pgMar, "footer") === null) setWAttr(pgMar, "footer", "720");
  if (getWAttr(pgMar, "gutter") === null) setWAttr(pgMar, "gutter", "0");

  return {
    sectW: Number(getWAttr(pgSz, "w") ?? wantW),
    leftTwip: appliedLeft,
    rightTwip: appliedRight,
  };
}

function getExplicitParaSizeHalfPt(
  el: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext
): number | undefined {
  for (const r of getParagraphVisibleRuns(el)) {
    const rPr = findDirectChild(r, "rPr");
    const sz = rPr ? findDirectChild(rPr, "sz") : null;
    const val = Number(getWAttr(sz, "val") ?? 0);
    if (val > 0) return val;
  }
  const stylePt = resolveStyleProp(styleCtx, pStyleVal, "sizePt");
  return stylePt && stylePt > 0 ? Math.round(stylePt * 2) : undefined;
}

function isImmediatelyAfterSectionBreak(
  blocks: ClassifiedBlock[],
  bIdx: number,
  removedSet: Set<Element>
): boolean {
  const cur = blocks[bIdx];
  if (!cur) return false;
  if (cur.precededBySectionBreak) return true;
  for (let k = bIdx - 1; k >= 0; k--) {
    const prev = blocks[k];
    if (prev.el.localName === "p") {
      const prevPr = findDirectChild(prev.el, "pPr");
      if (prevPr && findDirectChild(prevPr, "sectPr")) {
        return true;
      }
    }
    if (removedSet.has(prev.el)) continue;
    if (
      prev.role === "empty" ||
      prev.role === "hidden-anchor" ||
      (prev.role === "protected-empty" &&
        !hasParagraphMath(prev.el) &&
        !hasParagraphDrawing(prev.el))
    ) {
      continue;
    }
    return false;
  }
  return false;
}

function computeTocLeftTwip(rawText: string, existingLeftTwip: number): number {
  const leadRaw = (rawText.match(/^(?: +|\t+)/) ?? [""])[0];
  const spaceEquiv = leadRaw.replace(/\t/g, "    ").length;
  const trimmed = rawText.trim();
  if (!trimmed) return 0;

  if (
    /^(?:LAPORAN\s+(?:AKHIR|MAGANG|KERJA|PRAKTIK|PKL|KP)|LEMBAR\b|HALAMAN\b|SURAT\b|KATA\s+PENGANTAR|ABSTRAK\b|ABSTRACT\b|DAFTAR\b|DOKUMENTASI\b|LAMPIRAN\b|BAB\b|REFERENCES\b|BIBLIOGRAPHY\b|WORKS\s+CITED\b|RINGKASAN\b)/i.test(
      trimmed
    )
  ) {
    return 0;
  }

  if (/^\d+\.\d+\.\d+\.\d+\b/.test(trimmed)) return 1020;
  if (/^\d+\.\d+\.\d+\b/.test(trimmed)) return 680;
  if (/^(?:\d+\.\d+|[A-Z]\.\d+)\b/.test(trimmed)) return 340;

  if (existingLeftTwip > 0) {
    return Math.min(1440, existingLeftTwip);
  }
  if (spaceEquiv >= 9) return 1020;
  if (spaceEquiv >= 5) return 680;
  if (spaceEquiv >= 2) return 340;
  return 0;
}

function isLikelyTocTable(tbl: Element, prevNonEmptyRole?: BlockRole): boolean {
  if (prevNonEmptyRole === "toc-heading") return true;
  const rows = findDirectChildren(tbl, "tr");
  if (rows.length < 4) return false;
  let tocRowMatches = 0;
  for (const tr of rows) {
    const tcs = findDirectChildren(tr, "tc");
    if (tcs.length < 2 || tcs.length > 3) continue;
    const first = getParagraphText(findDirectChild(tcs[0], "p") ?? tcs[0]).trim();
    const last = getParagraphText(findDirectChild(tcs[tcs.length - 1], "p") ?? tcs[tcs.length - 1]).trim();
    if (
      /^(?:[ivxlcdm]+|\d+)$/i.test(last) &&
      /^(?:BAB\b|DAFTAR\b|KATA\b|LEMBAR\b|SURAT\b|\d+\.\d+\b)/i.test(first)
    ) {
      tocRowMatches++;
    }
  }
  return tocRowMatches >= 3;
}

function isStrictDataTable(tbl: Element): boolean {
  const rows = findDirectChildren(tbl, "tr");
  return (
    rows.length >= 2 &&
    rows.some((row) => findDirectChildren(row, "tc").length >= 2)
  );
}

function refineClassifiedBlocks(
  blocks: ClassifiedBlock[],
  rule: FormatRule,
  styleCtx: ResolvedStyleContext
): ClassifiedBlock[] {
  const nextNonEmptyRole = (fromIdx: number): BlockRole | undefined => {
    for (let j = fromIdx + 1; j < blocks.length; j++) {
      const r = blocks[j].role;
      if (r === "empty" || r === "hidden-anchor") continue;
      if (r === "protected-empty") {
        const pPr = findDirectChild(blocks[j].el, "pPr");
        if (pPr && findDirectChild(pPr, "sectPr")) return undefined;
        continue;
      }
      return r;
    }
    return undefined;
  };

  let inAppendixZone = false;
  for (let i = 0; i < blocks.length; i++) {
    const blk = blocks[i];
    if (blk.role === "abstract-heading" && rule.hasCoverPage === true && rule.columns === 1) {
      blk.role = "h1";
      continue;
    }
    if (blk.role === "h1") {
      if (/^LAMPIRAN(?:\s+[A-Z0-9]+)?\b/i.test(blk.text)) {
        inAppendixZone = true;
      } else if (
        BAB_ONLY_RE.test(blk.text) ||
        /^BAB\s+[IVXLCDM0-9]+\b/i.test(blk.text) ||
        BIB_HEADING_RE.test(blk.text)
      ) {
        inAppendixZone = false;
      } else if (
        inAppendixZone &&
        !blk.hasPageBreak &&
        !blk.precededBySectionBreak &&
        !/^(?:DOKUMENTASI|DAFTAR\b)/i.test(blk.text)
      ) {
        // Sub-header institusi / judul berkas di dalam LAMPIRAN tanpa jeda halaman jangan dipaksa H1 + pageBreakBefore
        const hpPr = findDirectChild(blk.el, "pPr");
        const hjc =
          getWAttr(hpPr ? findDirectChild(hpPr, "jc") : null, "val") ??
          resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
          "left";
        blk.role =
          hjc === "center" || isAllCapsInstitutionOrTitle(blk.text, blk.hasSoftBreak)
            ? "caption"
            : "signature";
      }
      continue;
    }
    if (blk.role === "signature") {
      const spPr = findDirectChild(blk.el, "pPr");
      const sjc =
        getWAttr(spPr ? findDirectChild(spPr, "jc") : null, "val") ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
        "left";
      if (sjc === "center" && isAllCapsInstitutionOrTitle(blk.text, blk.hasSoftBreak)) {
        blk.role = "caption";
      }
      continue;
    }
    if (blk.role === "body" && blk.el.localName === "p") {
      const txt = blk.text;
      if (!txt) continue;

      // Caption ber-kurung (mis. "(Dokumentasi proyek ...)", "(Sumber: ...)")
      if (
        /^\((?:Dokumentasi|Sumber|Source|Gambar|Foto|Pict|Picture|Figure|Table|Tabel|Lampiran|Ket\.?|Keterangan)\b[^()]{0,115}\)\.?$/i.test(
          txt
        )
      ) {
        blk.role = "caption";
        continue;
      }

      const pPr = findDirectChild(blk.el, "pPr");
      const jcVal =
        getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val") ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
        "left";
      const origBold = isParagraphBold(
        blk.el,
        resolveStyleProp(styleCtx, blk.pStyleVal, "bold") ?? false
      );

      if (/^\([^()]{3,90}\)\.?$/.test(txt) && jcVal === "center" && !/[.?!]\s/.test(txt)) {
        blk.role = "caption";
        continue;
      }

      // Label scan / lampiran pendek (center/bold atau bertanda "(Halaman N)") tepat sebelum gambar/media
      const nextRole = nextNonEmptyRole(i);
      if (
        nextRole === "media" &&
        txt.length <= 95 &&
        !/[.?!,;:]$/.test(txt) &&
        (jcVal === "center" ||
          origBold ||
          /\((?:halaman|hal\.?|page|bagian)\s*\d+\)\s*$/i.test(txt))
      ) {
        blk.role = "caption";
      }
    }
  }
  return blocks;
}

function getClassifiedBlocks(
  body: Element,
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  bulletNumKeys: Set<string> = new Set(),
  numberingDoc?: Document | null
): ClassifiedBlock[] {
  return refineClassifiedBlocks(
    classifyDocumentBlocks(
      getBodyChildren(body),
      rule,
      styleCtx,
      bulletNumKeys,
      numberingDoc
    ),
    rule,
    styleCtx
  );
}

function getHeadingIndentTwips(
  blk: ClassifiedBlock,
  styleCtx: ResolvedStyleContext,
  numberingMap: Map<string, NumberingLevelSpec>
): { leftTwip: number; visualLeftTwip: number } {
  const pPr = findDirectChild(blk.el, "pPr");
  const ind = pPr ? findDirectChild(pPr, "ind") : null;
  const numInfo = getActiveNumPrInfo(pPr);
  const numberingIndent = numInfo
    ? numberingMap.get(`${numInfo.numId}:${numInfo.ilvl}`)
    : undefined;
  const resolveStyleIndent = (
    prop: "leftIndTwip" | "hangingIndTwip"
  ): number | undefined => {
    if (!numInfo) return resolveStyleProp(styleCtx, blk.pStyleVal, prop);
    let styleId = blk.pStyleVal.trim() || styleCtx.defaultParagraphStyleId;
    const visited = new Set<string>();
    while (
      styleId &&
      styleId !== "Normal" &&
      styleId !== styleCtx.defaultParagraphStyleId &&
      !visited.has(styleId)
    ) {
      visited.add(styleId);
      const style = styleCtx.styles.get(styleId);
      if (!style) return undefined;
      if (style[prop] !== undefined) return style[prop];
      styleId = style.basedOn ?? "";
    }
    return undefined;
  };
  const rawLeft = getWAttr(ind, "left");
  const rawHanging = getWAttr(ind, "hanging");
  const leftTwip =
    rawLeft !== null && Number.isFinite(Number(rawLeft))
      ? Number(rawLeft)
      : resolveStyleIndent("leftIndTwip") ??
        numberingIndent?.leftTwip ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "leftIndTwip") ??
        0;
  const hangingTwip =
    rawHanging !== null && Number.isFinite(Number(rawHanging))
      ? Number(rawHanging)
      : resolveStyleIndent("hangingIndTwip") ??
        numberingIndent?.hangingTwip ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "hangingIndTwip") ??
        0;
  return {
    leftTwip,
    visualLeftTwip: Math.max(0, leftTwip - hangingTwip),
  };
}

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

export function hasApaTableBorders(rule: FormatRule): boolean {
  return (
    rule.id === "apa-standar" ||
    rule.table?.borderStyle === "apa-horizontal" ||
    rule.table?.borderStyle === "horizontal-only"
  );
}

export function hasH3Italic(rule: FormatRule): boolean {
  return rule.id === "apa-standar" || Boolean(rule.headings.h3Italic);
}

export function hasApaCaption(rule: FormatRule): boolean {
  return rule.id === "apa-standar" || rule.captionStyle === "apa";
}

export function hasAbstractNoIndent(rule: FormatRule): boolean {
  return rule.id === "apa-standar" || Boolean(rule.abstractNoIndent);
}

function getEffectivePaperDims(rule: FormatRule): { w: number; h: number } {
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

function getContentWidthTwip(rule: FormatRule): number {
  const paper = getEffectivePaperDims(rule);
  return Math.max(
    3600,
    Math.round(paper.w - cmToTwip(rule.marginsCm.left) - cmToTwip(rule.marginsCm.right))
  );
}

function getTableTargetWidthTwip(rule: FormatRule): number {
  const printable = getContentWidthTwip(rule);
  if (rule.columns === 2) {
    const gap = cmToTwip(rule.columnGapCm ?? 0.64);
    return Math.max(2400, Math.floor((printable - gap) / 2));
  }
  return printable;
}

function syncTocRightTabStops(
  doc: Document,
  pPr: Element,
  rightTabTwip: number,
  ensureIfMissing: boolean
): void {
  let tabsEl = findDirectChild(pPr, "tabs");
  let updatedAny = false;
  if (tabsEl) {
    for (const tabNode of findDirectChildren(tabsEl, "tab")) {
      const tVal = getWAttr(tabNode, "val");
      const tLeader = getWAttr(tabNode, "leader");
      const tPos = Number(getWAttr(tabNode, "pos") ?? 0);
      if (
        tVal === "right" ||
        tLeader === "dot" ||
        tLeader === "underscore" ||
        tLeader === "hyphen" ||
        tPos > rightTabTwip ||
        tPos >= 4500
      ) {
        setWAttr(tabNode, "pos", String(rightTabTwip));
        updatedAny = true;
      }
    }
  }
  if (!updatedAny && ensureIfMissing) {
    if (!tabsEl) {
      tabsEl = getOrCreateOrderedChild(doc, pPr, "tabs", PPR_SEQUENCE);
    }
    const tab = doc.createElementNS(W_NS, "w:tab");
    setWAttr(tab, "val", "right");
    setWAttr(tab, "leader", "dot");
    setWAttr(tab, "pos", String(rightTabTwip));
    tabsEl.appendChild(tab);
  }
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

function healTableCellParagraphs(tc: Element): void {
  const rawPs = findDirectChildren(tc, "p");
  if (rawPs.length > 1) {
    for (const cp of rawPs) {
      if (!getParagraphText(cp) && !hasParagraphDrawing(cp)) {
        tc.removeChild(cp);
      }
    }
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
  preserveLayoutStyle = false,
  isTocTable = false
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
          setSpacing(doc, pPr, 240, 20, 20);
          continue;
        }

        const tocLeft =
          isTocTable && cIdx === 0
            ? computeTocLeftTwip(rawTxtBeforeClean, preLeftTwip)
            : 0;
        setIndent(doc, pPr, { left: tocLeft, firstLine: 0 });
        removeDirectChildren(pPr, "tabs");
        setSpacing(doc, pPr, 240, 20, 20);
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

function normalizeTable(
  doc: Document,
  tbl: Element,
  rule: FormatRule,
  sectionPrintableTwip?: number,
  isTocTable = false
): void {
  const font = rule.fontFamily;
  const isTwoColumn = rule.columns === 2;
  const targetColW = sectionPrintableTwip ?? getTableTargetWidthTwip(rule);

  let rows = findDirectChildren(tbl, "tr");
  if (rows.length === 0) return;

  const isKeyValue = isKeyValueFormTable(rows);
  const hasHeader = !isKeyValue && isTableHeaderRow(rows);
  const isApaTable = hasApaTableBorders(rule);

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

  removeDirectChildren(tblPr, "tblBorders");
  const borders = getOrCreateOrderedChild(doc, tblPr, "tblBorders", TBLPR_SEQUENCE);
  for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
    const b = doc.createElementNS(W_NS, `w:${side}`);
    if (isApaTable) {
      setWAttr(b, "val", "none");
      setWAttr(b, "sz", "0");
      setWAttr(b, "space", "0");
      setWAttr(b, "color", "auto");
    } else {
      setWAttr(b, "val", "single");
      setWAttr(b, "sz", "4");
      setWAttr(b, "space", "0");
      setWAttr(b, "color", "999999");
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

  const cellFontHalfPt = Math.round(tableFontPt * 2);
  const rawHeaderFill = rule.table?.headerFill ?? "EAEAEA";
  const headerFill =
    isApaTable || rawHeaderFill.toLowerCase() === "none" ? "auto" : rawHeaderFill;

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
        if (isApaTable) {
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
        setSpacing(doc, pPr, 240, 20, 20);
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
          !isKeyValue &&
          !isTocTable &&
          ((gridSpan === 1 && colAllShortCentered[effectiveColIdx]) ||
            (txt.length <= 4 && /^\d+\.?$/.test(txt)));
        const targetCellJc =
          isTocTable && cIdx === 0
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
          bold:
            isHeader && !isApaTable
              ? true
              : isKeyLabelCell
              ? true
              : isKeyValue && rIdx === 0 && cIdx === 1
              ? false
              : undefined,
          italic: isHeader && !isApaTable ? false : undefined,
          caps: false,
        });
      }
    }
  });
}

function syncStylesXml(
  stylesDoc: Document,
  rule: FormatRule,
  autoCorrect = true,
  headingStylesWithNumPr: ReadonlySet<string> = new Set()
): void {
  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
  const h2HalfPt = Math.round(rule.headings.h2Pt * 2);
  const h3HalfPt = Math.round(rule.headings.h3Pt * 2);
  const h4HalfPt = Math.round((rule.headings.h4Pt ?? rule.headings.h3Pt) * 2);
  const lineTwip = Math.round(rule.lineSpacing * 240);
  const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
  const firstLineTwip = cmToTwip(rule.firstLineIndentCm);
  const isCustomTemplate = Boolean(
    rule.id.startsWith("custom-template-") ||
      rule.badge === "Dari Template" ||
      rule.id === "custom"
  );
  const isH3Italic = hasH3Italic(rule);
  const isApaCap = hasApaCaption(rule);
  const isApaHierarchy = rule.id === "apa-standar" || isApaCap;
  const apaIndentTwip = cmToTwip(rule.firstLineIndentCm || 1.27);

  // 1. Bersihkan docDefaults dari font/warna tema bawaan Word
  let docDefaults = stylesDoc.getElementsByTagNameNS(W_NS, "docDefaults")[0] ?? null;
  if (!docDefaults) {
    const root = stylesDoc.getElementsByTagNameNS(W_NS, "styles")[0];
    if (root) {
      docDefaults = stylesDoc.createElementNS(W_NS, "w:docDefaults");
      root.insertBefore(docDefaults, root.firstChild);
    }
  }
  if (docDefaults) {
    let rPrDef = findDirectChild(docDefaults, "rPrDefault");
    if (!rPrDef) {
      rPrDef = stylesDoc.createElementNS(W_NS, "w:rPrDefault");
      const pPrDefault = findDirectChild(docDefaults, "pPrDefault");
      if (pPrDefault) docDefaults.insertBefore(rPrDef, pPrDefault);
      else docDefaults.appendChild(rPrDef);
    }
    const defRPr = rPrDef
      ? getOrCreateOrderedChild(stylesDoc, rPrDef, "rPr", RPR_SEQUENCE)
      : null;
    if (defRPr) {
      const rFonts = getOrCreateOrderedChild(stylesDoc, defRPr, "rFonts", RPR_SEQUENCE);
      clearThemeFontAttrs(rFonts);
      setWAttr(rFonts, "ascii", font);
      setWAttr(rFonts, "hAnsi", font);
      setWAttr(rFonts, "cs", font);
      setWAttr(rFonts, "eastAsia", font);

      const sz = getOrCreateOrderedChild(stylesDoc, defRPr, "sz", RPR_SEQUENCE);
      setWAttr(sz, "val", String(bodyHalfPt));
      const szCs = getOrCreateOrderedChild(stylesDoc, defRPr, "szCs", RPR_SEQUENCE);
      setWAttr(szCs, "val", String(bodyHalfPt));
      sortChildrenBySequence(defRPr, RPR_SEQUENCE);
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
  const reqStyleIds = [
    "Normal",
    "Heading1",
    "Heading2",
    "Heading3",
    "Heading4",
    "ListParagraph",
    ...(isApaHierarchy ? ["Heading5"] : []),
    "Caption",
  ];
  if (stylesRoot && autoCorrect) {
    for (const reqId of reqStyleIds) {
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
      if (autoCorrect) {
        const tblPPr = findDirectChild(st, "pPr");
        if (tblPPr) {
          setIndent(stylesDoc, tblPPr, { left: 0, firstLine: 0 });
          sortChildrenBySequence(tblPPr, PPR_SEQUENCE);
          sortChildrenBySequence(st, STYLE_SEQUENCE);
        }
      }
      continue;
    }
    if (styleId === "FootnoteText" || styleId === "FootnoteTextChar") {
      if (autoCorrect) {
        const fnRPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);
        const fnFonts = getOrCreateOrderedChild(stylesDoc, fnRPr, "rFonts", RPR_SEQUENCE);
        clearThemeFontAttrs(fnFonts);
        setWAttr(fnFonts, "ascii", font);
        setWAttr(fnFonts, "hAnsi", font);
        setWAttr(fnFonts, "cs", font);
        setWAttr(fnFonts, "eastAsia", font);
        const fnColor = getOrCreateOrderedChild(stylesDoc, fnRPr, "color", RPR_SEQUENCE);
        clearThemeColorAttrs(fnColor);
        setWAttr(fnColor, "val", "000000");
        sortChildrenBySequence(fnRPr, RPR_SEQUENCE);
        sortChildrenBySequence(st, STYLE_SEQUENCE);
      }
      continue;
    }
    if (styleId && /^TOC\d*$/i.test(styleId)) {
      if (autoCorrect) {
        const tocPPr = findDirectChild(st, "pPr");
        if (tocPPr && findDirectChild(tocPPr, "tabs")) {
          syncTocRightTabStops(stylesDoc, tocPPr, getContentWidthTwip(rule), false);
          sortChildrenBySequence(tocPPr, PPR_SEQUENCE);
          sortChildrenBySequence(st, STYLE_SEQUENCE);
        }
      }
      continue;
    }
    if (
      styleId !== "Normal" &&
      styleId !== "Heading1" &&
      styleId !== "Heading2" &&
      styleId !== "Heading3" &&
      styleId !== "Heading4" &&
      styleId !== "Heading5" &&
      styleId !== "ListParagraph" &&
      styleId !== "Caption"
    ) {
      continue;
    }

    // Pastikan pPr SELALU berada sebelum rPr di dalam <w:style> sesuai CT_Style!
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
    setWAttr(color, "val", "000000");

    const szVal =
      styleId === "Heading1"
        ? h1HalfPt
        : styleId === "Heading2"
        ? h2HalfPt
        : styleId === "Heading3" || styleId === "Heading5"
        ? h3HalfPt
        : styleId === "Heading4"
        ? h4HalfPt
        : styleId === "Caption"
        ? bodyHalfPt
        : bodyHalfPt;

    const sz = getOrCreateOrderedChild(stylesDoc, rPr, "sz", RPR_SEQUENCE);
    setWAttr(sz, "val", String(szVal));
    const szCs = getOrCreateOrderedChild(stylesDoc, rPr, "szCs", RPR_SEQUENCE);
    setWAttr(szCs, "val", String(szVal));

    if (!autoCorrect) {
      sortChildrenBySequence(rPr, RPR_SEQUENCE);
      sortChildrenBySequence(st, STYLE_SEQUENCE);
      continue;
    }

    const pPr = getOrCreateOrderedChild(stylesDoc, st, "pPr", STYLE_SEQUENCE);
    if (styleId === "Normal") {
      setSpacing(stylesDoc, pPr, lineTwip, 0, spaceAfterTwip);
      setIndent(stylesDoc, pPr, { left: 0, firstLine: firstLineTwip });
      setAlignment(stylesDoc, pPr, rule.justifyBody ? "both" : "left");
    } else if (styleId === "ListParagraph") {
      if (firstLineTwip > 0 && !findDirectChild(pPr, "ind")) {
        setIndent(stylesDoc, pPr, { left: 720, hanging: 360 });
      }
    } else if (styleId === "Heading1") {
      const h1HasNumPr =
        getActiveNumPrInfo(pPr) !== null ||
        headingStylesWithNumPr.has(styleId ?? "");
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      if (rule.headings.h1Bold === false) {
        setWAttr(b, "val", "0");
        const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
        setWAttr(bCs, "val", "0");
      } else {
        removeWAttr(b, "val");
        const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
        removeWAttr(bCs, "val");
      }
      const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
      setWAttr(it, "val", "0");
      const itCs = getOrCreateOrderedChild(stylesDoc, rPr, "iCs", RPR_SEQUENCE);
      setWAttr(itCs, "val", "0");
      if (rule.headings.h1Uppercase) {
        const caps = getOrCreateOrderedChild(stylesDoc, rPr, "caps", RPR_SEQUENCE);
        removeWAttr(caps, "val");
      } else {
        removeDirectChildren(rPr, "caps");
      }
      setAlignment(stylesDoc, pPr, rule.headings.h1Center ? "center" : "left");
      const h1AfterTwip =
        rule.spaceAfterPt === 0 ? 0 : isCustomTemplate ? spaceAfterTwip : 240;
      if (!h1HasNumPr) {
        setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
        setSpacing(stylesDoc, pPr, lineTwip, 0, h1AfterTwip);
      } else if (!findDirectChild(pPr, "spacing")) {
        setSpacing(stylesDoc, pPr, lineTwip, 0, h1AfterTwip);
      }
      const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "0");
    } else if (
      styleId === "Heading2" ||
      styleId === "Heading3" ||
      styleId === "Heading4" ||
      styleId === "Heading5"
    ) {
      const styleHasNumPr =
        getActiveNumPrInfo(pPr) !== null ||
        headingStylesWithNumPr.has(styleId ?? "");
      const setHeadingRunStyle = (boldOn: boolean, italicOn: boolean) => {
        const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
        const bCs = getOrCreateOrderedChild(stylesDoc, rPr, "bCs", RPR_SEQUENCE);
        if (boldOn) {
          removeWAttr(b, "val");
          removeWAttr(bCs, "val");
        } else {
          setWAttr(b, "val", "0");
          setWAttr(bCs, "val", "0");
        }
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        const itCs = getOrCreateOrderedChild(stylesDoc, rPr, "iCs", RPR_SEQUENCE);
        if (italicOn) {
          removeWAttr(it, "val");
          removeWAttr(itCs, "val");
        } else {
          setWAttr(it, "val", "0");
          setWAttr(itCs, "val", "0");
        }
        removeDirectChildren(rPr, "caps");
        setAlignment(stylesDoc, pPr, "left");
        if (rule.spaceAfterPt === 0 && (!styleHasNumPr || !findDirectChild(pPr, "spacing"))) {
          setSpacing(stylesDoc, pPr, lineTwip, 0, 0);
        }
      };

      if (styleId === "Heading2") {
        setHeadingRunStyle(true, false);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "1");
      } else if (styleId === "Heading3") {
        setHeadingRunStyle(true, isH3Italic);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, {
            left: !isH3Italic && !isApaHierarchy && rule.headings.indentSubheadings ? 340 : 0,
            firstLine: 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "2");
      } else if (styleId === "Heading4") {
        setHeadingRunStyle(!(!isApaHierarchy && rule.headings.indentSubheadings), false);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, {
            left: !isApaHierarchy && rule.headings.indentSubheadings ? 680 : 0,
            firstLine: isApaHierarchy ? apaIndentTwip : 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "3");
      } else {
        setHeadingRunStyle(true, true);
        if (!styleHasNumPr) {
          setIndent(stylesDoc, pPr, {
            left: 0,
            firstLine: isApaHierarchy ? apaIndentTwip : 0,
          });
        }
        const ol = getOrCreateOrderedChild(stylesDoc, pPr, "outlineLvl", PPR_SEQUENCE);
        setWAttr(ol, "val", "4");
      }
    } else if (styleId === "Caption") {
      const b = getOrCreateOrderedChild(stylesDoc, rPr, "b", RPR_SEQUENCE);
      removeWAttr(b, "val");
      const existingCapIt = findDirectChild(rPr, "i");
      const existingCapItVal = existingCapIt
        ? (getWAttr(existingCapIt, "val") ?? "").toLowerCase()
        : null;
      const hadItalicCaptionStyle =
        existingCapIt !== null && existingCapItVal !== "0" && existingCapItVal !== "false";
      if (isApaCap || !hadItalicCaptionStyle) {
        const it = getOrCreateOrderedChild(stylesDoc, rPr, "i", RPR_SEQUENCE);
        setWAttr(it, "val", "0");
      }
      setAlignment(stylesDoc, pPr, isApaCap ? "left" : "center");
      setIndent(stylesDoc, pPr, { left: 0, firstLine: 0 });
      if (isApaCap) {
        setSpacing(stylesDoc, pPr, lineTwip, 0, 0);
      }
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

type PageNumberMode = NonNullable<FormatRule["pageNumbering"]>;

const STRICT_SIGNATURE_DATE_RE =
  /^(?:\[[^\]]+\],\s*(?:\d{1,2}\s+)?\w+\s+\d{4}|[A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,2},\s+(?:(?:\d{1,2}\s+)?(?:Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|January|February|March|April|May|June|July|August|September|October|November|December|\w+)\s+\d{4}|\[[^\]]+\]))\s*$/;

const STRICT_SIGNATURE_LABEL_RE =
  /^(?:Mengetahui|Menyetujui|Disetujui(?:\s+oleh)?|Diperiksa(?:\s+oleh)?|Disahkan(?:\s+oleh)?|Ketua(?:\s+[A-Za-z .]+)?|Sekretaris|Bendahara|Dekan|Rektor|Kepala(?:\s+[A-Za-z .]+)?|Koordinator|Pembimbing(?:\s+[A-Za-z .]+)?|Dosen\s+Pembimbing|Penguji(?:\s+\d+)?|Penulis|Penyusun|Mahasiswa|Hormat\s+(?:kami|saya)|Yang\s+membuat\s+pernyataan)\s*[,:]?\s*$/i;

function isAllCapsInstitutionOrTitle(txt: string, hasSoftBreak: boolean): boolean {
  if (!txt || txt !== txt.toUpperCase() || !/[A-Z]{3,}/.test(txt)) return false;
  return (
    hasSoftBreak ||
    /\b(?:SEKOLAH\s+TINGGI|UNIVERSITAS|INSTITUT|POLITEKNIK|FAKULTAS|PROGRAM\s+STUDI|YAYASAN|KEMENTERIAN|BUKU\s+INDUK|SURAT\s+(?:PENGANTAR|PENERIMAAN|KETERANGAN)|LEMBAR|DAFTAR)\b/.test(
      txt
    )
  );
}

function resolvePageNumberingMode(rule: FormatRule): PageNumberMode {
  if (rule.pageNumbering) return rule.pageNumbering;
  if (
    rule.hasCoverPage &&
    rule.columns === 1 &&
    rule.justifyBody &&
    rule.headings.h1PageBreak
  ) {
    return {
      mode: "kampus",
      position: "bottom-center",
      suppressCover: true,
      frontMatterRoman: true,
      restartBodyAtOne: true,
    };
  }
  if (rule.columns === 1 && !rule.justifyBody) {
    return {
      mode: "international",
      position: "top-right",
      suppressCover: hasApaCaption(rule) ? false : Boolean(rule.hasCoverPage),
    };
  }
  return {
    mode: "standard",
    position: "bottom-center",
  };
}

function hasPageFieldInXml(xmlDoc: Document): boolean {
  const instrs = xmlDoc.getElementsByTagNameNS(W_NS, "instrText");
  for (let i = 0; i < instrs.length; i++) {
    if (/\bPAGE\b/i.test(instrs[i].textContent ?? "")) return true;
  }
  const flds = xmlDoc.getElementsByTagNameNS(W_NS, "fldSimple");
  for (let i = 0; i < flds.length; i++) {
    if (/\bPAGE\b/i.test(getWAttr(flds[i], "instr") ?? "")) return true;
  }
  return false;
}

function inspectHeaderFooterContent(xmlDoc: Document): {
  hasPageField: boolean;
  hasRunningText: boolean;
  hasRightTab: boolean;
} {
  const hasPageField = hasPageFieldInXml(xmlDoc);
  let hasRightTab = false;
  let runningText = "";
  const ps = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    let fieldDepth = 0;
    let inFieldResult = false;
    const runs = getParagraphVisibleRuns(ps[i]);
    for (const r of runs) {
      const flds = findDirectChildren(r, "fldChar");
      for (const fc of flds) {
        const tp = getWAttr(fc, "fldCharType");
        if (tp === "begin") fieldDepth++;
        else if (tp === "separate" && fieldDepth > 0) inFieldResult = true;
        else if (tp === "end") {
          if (fieldDepth > 0) fieldDepth--;
          if (fieldDepth === 0) inFieldResult = false;
        }
      }
      if (!inFieldResult && fieldDepth === 0) {
        if (findDirectChildren(r, "tab").length > 0) hasRightTab = true;
        runningText += getRunText(r);
      }
    }
  }
  return {
    hasPageField,
    hasRunningText: runningText.trim().length > 0,
    hasRightTab,
  };
}

interface HeaderFooterPartMeta {
  kind: "header" | "footer";
  align: string;
  hasPageField: boolean;
  hasRunningText: boolean;
  hasRightTab: boolean;
}

interface PageNumberAuditSummary {
  hasPageNumbers: boolean;
  summary: string;
  relMap: Map<string, string>;
  partMeta: Map<string, HeaderFooterPartMeta>;
}

async function inspectDocumentPageNumbers(
  zip: JSZip,
  doc: Document,
  parser: DOMParser
): Promise<PageNumberAuditSummary> {
  const relsFile = zip.file("word/_rels/document.xml.rels");
  const relMap = new Map<string, string>();
  if (relsFile) {
    const relDoc = parser.parseFromString(await relsFile.async("text"), "application/xml");
    const rels = relDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < rels.length; i++) {
      const id = rels[i].getAttribute("Id") ?? "";
      const target = rels[i].getAttribute("Target") ?? "";
      if (id && target) {
        const cleanTarget = target.startsWith("word/") ? target : `word/${target.replace(/^\/+/, "")}`;
        relMap.set(id, cleanTarget);
      }
    }
  }

  const partMeta = new Map<string, HeaderFooterPartMeta>();
  for (const name of Object.keys(zip.files)) {
    const m = /^word\/(header|footer)\d*\.xml$/i.exec(name);
    if (!m) continue;
    const part = zip.file(name);
    if (!part) continue;
    const hfDoc = parser.parseFromString(await part.async("text"), "application/xml");
    if (hfDoc.getElementsByTagName("parsererror").length > 0) continue;
    const contentInfo = inspectHeaderFooterContent(hfDoc);
    if (contentInfo.hasPageField) {
      const p = hfDoc.getElementsByTagNameNS(W_NS, "p")[0];
      const pPr = p ? findDirectChild(p, "pPr") : null;
      const jc = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val") ?? "left";
      partMeta.set(name, {
        kind: m[1].toLowerCase() as "header" | "footer",
        align: jc,
        ...contentInfo,
      });
    }
  }

  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  let sawCoverSuppressed = false;
  let sawLowerRoman = false;
  let sawLowerRomanStart = "";
  let sawDecimal = false;
  let sawTopRight = false;
  let sawBottomCenter = false;
  let hasAnyReferencedPage = false;

  for (let s = 0; s < sectPrs.length; s++) {
    const sp = sectPrs[s];
    const hdrRefs = findDirectChildren(sp, "headerReference");
    const ftrRefs = findDirectChildren(sp, "footerReference");
    let sectHasPage = false;
    for (const ref of [...hdrRefs, ...ftrRefs]) {
      const rId = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
      const target = relMap.get(rId);
      const info = target ? partMeta.get(target) : undefined;
      if (info) {
        sectHasPage = true;
        hasAnyReferencedPage = true;
        if (info.kind === "header" && (info.align === "right" || info.hasRightTab)) {
          sawTopRight = true;
        }
        if (info.kind === "footer" && info.align === "center") sawBottomCenter = true;
      }
    }
    const pnt = findDirectChild(sp, "pgNumType");
    const fmt = getWAttr(pnt, "fmt") ?? "";
    const titlePg = findDirectChild(sp, "titlePg") !== null;
    if (s === 0 && (titlePg || (!sectHasPage && sectPrs.length > 1))) {
      sawCoverSuppressed = true;
    }
    if (sectHasPage) {
      if (fmt === "lowerRoman") {
        sawLowerRoman = true;
        if (!sawLowerRomanStart) sawLowerRomanStart = getWAttr(pnt, "start") ?? "1";
      } else {
        sawDecimal = true;
      }
    }
  }

  if (!hasAnyReferencedPage) {
    return {
      hasPageNumbers: false,
      summary: "Belum ada nomor halaman otomatis",
      relMap,
      partMeta,
    };
  }

  const parts: string[] = [];
  if (sawCoverSuppressed) parts.push("Cover tanpa no.");
  if (sawLowerRoman) {
    parts.push(sawLowerRomanStart === "2" ? "Romawi (ii, iii)" : "Romawi (i, ii)");
  }
  if (sawDecimal) {
    if (sawTopRight && !sawBottomCenter) parts.push("Arab kanan atas (1, 2...)");
    else if (sawBottomCenter) parts.push("Arab tengah bawah (1, 2...)");
    else parts.push("Arab (1, 2...)");
  }
  return {
    hasPageNumbers: true,
    summary: parts.join(" · ") || "Nomor halaman aktif",
    relMap,
    partMeta,
  };
}

function buildPageNumberXml(
  parser: DOMParser,
  font: string,
  sizeHalfPt: number,
  align: "center" | "right",
  rootTag: "hdr" | "ftr",
  options?: { fieldSwitch?: string; cachedText?: string }
): Document {
  const rootName = rootTag === "hdr" ? "w:hdr" : "w:ftr";
  const xml = parser.parseFromString(
    `<${rootName} xmlns:w="${W_NS}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/><w:jc w:val="${align}"/></w:pPr></w:p></${rootName}>`,
    "application/xml"
  );
  const p = xml.getElementsByTagNameNS(W_NS, "p")[0];
  const makeRPr = () => {
    const rPr = xml.createElementNS(W_NS, "w:rPr");
    const rFonts = xml.createElementNS(W_NS, "w:rFonts");
    setWAttr(rFonts, "ascii", font);
    setWAttr(rFonts, "hAnsi", font);
    setWAttr(rFonts, "cs", font);
    setWAttr(rFonts, "eastAsia", font);
    rPr.appendChild(rFonts);
    const col = xml.createElementNS(W_NS, "w:color");
    setWAttr(col, "val", "000000");
    rPr.appendChild(col);
    const sz = xml.createElementNS(W_NS, "w:sz");
    setWAttr(sz, "val", String(sizeHalfPt));
    rPr.appendChild(sz);
    const szCs = xml.createElementNS(W_NS, "w:szCs");
    setWAttr(szCs, "val", String(sizeHalfPt));
    rPr.appendChild(szCs);
    return rPr;
  };
  const appendRun = (childFactory: () => Element) => {
    const r = xml.createElementNS(W_NS, "w:r");
    r.appendChild(makeRPr());
    r.appendChild(childFactory());
    p.appendChild(r);
  };
  appendRun(() => {
    const fc = xml.createElementNS(W_NS, "w:fldChar");
    setWAttr(fc, "fldCharType", "begin");
    if (rootTag === "ftr") {
      setWAttr(fc, "dirty", "true");
    }
    return fc;
  });
  appendRun(() => {
    const instr = xml.createElementNS(W_NS, "w:instrText");
    instr.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
    instr.textContent = options?.fieldSwitch ?? " PAGE ";
    return instr;
  });
  appendRun(() => {
    const fc = xml.createElementNS(W_NS, "w:fldChar");
    setWAttr(fc, "fldCharType", "separate");
    return fc;
  });
  appendRun(() => {
    const t = xml.createElementNS(W_NS, "w:t");
    t.textContent = options?.cachedText ?? "1";
    return t;
  });
  appendRun(() => {
    const fc = xml.createElementNS(W_NS, "w:fldChar");
    setWAttr(fc, "fldCharType", "end");
    return fc;
  });
  return xml;
}

class OoxmlPartManager {
  private relsDoc: Document;
  private ctDoc: Document | null;
  private maxRid = 0;
  private maxHdrNum = 0;
  private maxFtrNum = 0;
  private dirtyRels = false;
  private dirtyCt = false;

  constructor(
    private zip: JSZip,
    private parser: DOMParser,
    private serializer: XMLSerializer,
    relsXmlText: string | null,
    ctXmlText: string | null
  ) {
    this.relsDoc = relsXmlText
      ? parser.parseFromString(relsXmlText, "application/xml")
      : parser.parseFromString(
          `<Relationships xmlns="${RELS_NS}"/>`,
          "application/xml"
        );
    this.ctDoc = ctXmlText ? parser.parseFromString(ctXmlText, "application/xml") : null;

    const rels = this.relsDoc.getElementsByTagName("Relationship");
    for (let i = 0; i < rels.length; i++) {
      const m = /^rId(\d+)$/i.exec(rels[i].getAttribute("Id") ?? "");
      if (m) this.maxRid = Math.max(this.maxRid, Number(m[1]));
    }
    for (const name of Object.keys(zip.files)) {
      const hm = /^word\/header(\d+)\.xml$/i.exec(name);
      if (hm) this.maxHdrNum = Math.max(this.maxHdrNum, Number(hm[1]));
      const fm = /^word\/footer(\d+)\.xml$/i.exec(name);
      if (fm) this.maxFtrNum = Math.max(this.maxFtrNum, Number(fm[1]));
    }
  }

  createPagePart(
    kind: "header" | "footer",
    font: string,
    sizeHalfPt: number,
    align: "center" | "right",
    options?: { fieldSwitch?: string; cachedText?: string }
  ): string {
    const fileBase =
      kind === "header" ? `header${++this.maxHdrNum}.xml` : `footer${++this.maxFtrNum}.xml`;
    const partPath = `word/${fileBase}`;
    const rId = `rId${++this.maxRid}`;

    const partXml = buildPageNumberXml(
      this.parser,
      font,
      sizeHalfPt,
      align,
      kind === "header" ? "hdr" : "ftr",
      options
    );
    this.zip.file(partPath, this.serializer.serializeToString(partXml), {
      createFolders: false,
    });

    const rel = this.relsDoc.createElementNS(RELS_NS, "Relationship");
    rel.setAttribute("Id", rId);
    rel.setAttribute(
      "Type",
      `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${kind}`
    );
    rel.setAttribute("Target", fileBase);
    this.relsDoc.documentElement.appendChild(rel);
    this.dirtyRels = true;

    if (this.ctDoc) {
      const partName = `/${partPath}`;
      const overrides = this.ctDoc.getElementsByTagName("Override");
      let exists = false;
      for (let i = 0; i < overrides.length; i++) {
        if (overrides[i].getAttribute("PartName") === partName) {
          exists = true;
          break;
        }
      }
      if (!exists) {
        const ov = this.ctDoc.createElementNS(CT_NS, "Override");
        ov.setAttribute("PartName", partName);
        ov.setAttribute(
          "ContentType",
          `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`
        );
        this.ctDoc.documentElement.appendChild(ov);
        this.dirtyCt = true;
      }
    }

    return rId;
  }

  pruneUnusedParts(doc: Document): void {
    const activeRids = new Set<string>();
    const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
    for (let s = 0; s < sectPrs.length; s++) {
      for (const ref of [
        ...findDirectChildren(sectPrs[s], "headerReference"),
        ...findDirectChildren(sectPrs[s], "footerReference"),
      ]) {
        const rid = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
        if (rid) activeRids.add(rid);
      }
    }

    const removedPartPaths = new Set<string>();
    const rels = Array.from(this.relsDoc.getElementsByTagName("Relationship"));
    for (const rel of rels) {
      const type = rel.getAttribute("Type") ?? "";
      if (!/\/(?:header|footer)$/i.test(type)) continue;
      const id = rel.getAttribute("Id") ?? "";
      const target = rel.getAttribute("Target") ?? "";
      if (!activeRids.has(id)) {
        rel.parentNode?.removeChild(rel);
        this.dirtyRels = true;
        if (target) {
          const norm = target.startsWith("word/")
            ? target
            : `word/${target.replace(/^\/+/, "")}`;
          removedPartPaths.add(norm);
        }
      }
    }

    for (const partPath of removedPartPaths) {
      if (this.zip.file(partPath)) {
        this.zip.remove(partPath);
      }
      if (this.ctDoc) {
        const partName = `/${partPath}`;
        const overrides = Array.from(this.ctDoc.getElementsByTagName("Override"));
        for (const ov of overrides) {
          if (ov.getAttribute("PartName") === partName) {
            ov.parentNode?.removeChild(ov);
            this.dirtyCt = true;
          }
        }
      }
    }
  }

  commit(): void {
    if (this.dirtyRels) {
      this.zip.file(
        "word/_rels/document.xml.rels",
        this.serializer.serializeToString(this.relsDoc),
        { createFolders: false }
      );
    }
    if (this.dirtyCt && this.ctDoc) {
      this.zip.file("[Content_Types].xml", this.serializer.serializeToString(this.ctDoc), {
        createFolders: false,
      });
    }
  }
}

function stripPageBreakFromElement(p: Element): void {
  const pPr = findDirectChild(p, "pPr");
  if (pPr) removeDirectChildren(pPr, "pageBreakBefore");
  const runs = findDirectChildren(p, "r");
  for (const r of runs) {
    const brs = findDirectChildren(r, "br");
    for (const br of brs) {
      if (getWAttr(br, "type") === "page") {
        r.removeChild(br);
      }
    }
    if (r.childNodes.length === 0 && r.parentNode === p) {
      p.removeChild(r);
    }
  }
}

function ensureAttachedSectPr(
  doc: Document,
  p: Element,
  typeVal?: "continuous"
): Element {
  stripPageBreakFromElement(p);
  const pPr = getOrCreateFirstChild(doc, p, "pPr");
  let sect = findDirectChild(pPr, "sectPr");
  if (!sect) {
    sect = doc.createElementNS(W_NS, "w:sectPr");
    pPr.appendChild(sect);
    sortChildrenBySequence(pPr, PPR_SEQUENCE);
  }
  if (typeVal) {
    const tp = getOrCreateOrderedChild(doc, sect, "type", SECTPR_SEQUENCE);
    setWAttr(tp, "val", typeVal);
  }
  return sect;
}

function hasSectPrBetweenElements(
  bodyChildren: Element[],
  startExclusiveIdx: number,
  endExclusiveIdx: number
): boolean {
  for (let i = Math.max(0, startExclusiveIdx); i < endExclusiveIdx; i++) {
    const el = bodyChildren[i];
    if (el.localName === "p") {
      const pPr = findDirectChild(el, "pPr");
      if (pPr && findDirectChild(pPr, "sectPr")) return true;
    }
  }
  return false;
}

async function setupSectionsAndPageNumbering(
  doc: Document,
  body: Element,
  zip: JSZip,
  parser: DOMParser,
  serializer: XMLSerializer,
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  bulletNumKeys: Set<string>,
  numberingDoc: Document | null,
  autoCorrect = true,
  mode: ProcessingMode | "legacy" = "legacy",
  aiAnalysis?: AiDocumentAnalysis,
  origParaIndicesMap?: WeakMap<Element, number[]>
): Promise<{
  blocks: ClassifiedBlock[];
  sectionMaxWidthEmu: number[];
  sectionPrintableTwip: number[];
}> {
  if (!autoCorrect || mode === "standard") {
    const blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
    const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
    const targetPaper = getEffectivePaperDims(rule);
    const sectionMaxWidthEmu: number[] = [];
    const sectionPrintableTwip: number[] = [];

    for (let s = 0; s < sectPrs.length; s++) {
      const sectPr = sectPrs[s];
      let pgSz = findDirectChild(sectPr, "pgSz");
      let pgMar = findDirectChild(sectPr, "pgMar");
      let cols = findDirectChild(sectPr, "cols");

      if (mode === "standard" || sectPrs.length === 1) {
        const synced = syncSectionPaperAndMargins(
          doc,
          sectPr,
          rule,
          targetPaper,
          mode === "standard"
        );
        pgSz = findDirectChild(sectPr, "pgSz");
        pgMar = findDirectChild(sectPr, "pgMar");

        if (mode === "standard" && sectPrs.length === 1 && autoCorrect) {
          cols = getOrCreateOrderedChild(doc, sectPr, "cols", SECTPR_SEQUENCE);
          setWAttr(cols, "num", String(rule.columns));
          setWAttr(cols, "space", String(cmToTwip(rule.columnGapCm ?? 0.64)));
        }

        sortChildrenBySequence(sectPr, SECTPR_SEQUENCE);
        const secCols = Math.max(1, Number(getWAttr(cols, "num") ?? 1));
        const secGap = Number(getWAttr(cols, "space") ?? 720);
        const printableTwip =
          secCols >= 2
            ? Math.max(
                2400,
                Math.floor((synced.sectW - synced.leftTwip - synced.rightTwip - secGap) / secCols)
              )
            : Math.max(3600, synced.sectW - synced.leftTwip - synced.rightTwip);
        sectionPrintableTwip.push(printableTwip);
        sectionMaxWidthEmu.push(printableTwip * 635);
        continue;
      }

      const rawW = Number(getWAttr(pgSz, "w") ?? targetPaper.w);
      const rawLeft = Number(getWAttr(pgMar, "left") ?? cmToTwip(rule.marginsCm.left));
      const rawRight = Number(getWAttr(pgMar, "right") ?? cmToTwip(rule.marginsCm.right));
      const secCols = Math.max(1, Number(getWAttr(cols, "num") ?? 1));
      const secGap = Number(getWAttr(cols, "space") ?? 720);
      const printableTwip =
        secCols >= 2
          ? Math.max(2400, Math.floor((rawW - rawLeft - rawRight - secGap) / secCols))
          : Math.max(3600, rawW - rawLeft - rawRight);
      sectionPrintableTwip.push(printableTwip);
      sectionMaxWidthEmu.push(printableTwip * 635);
    }

    return { blocks, sectionMaxWidthEmu, sectionPrintableTwip };
  }

  const pnCfg = resolvePageNumberingMode(rule);
  const initialPageSummary = await inspectDocumentPageNumbers(zip, doc, parser);
  const initialBlocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);

  // Tentukan titik batas Cover, Bagian Awal -> Bagian Isi (BAB I), dan 2-Kolom Continuous
  let lastCoverIdx = -1;
  for (let i = 0; i < initialBlocks.length; i++) {
    const b = initialBlocks[i];
    if (b.role === "cover" || b.role === "cover-table") {
      lastCoverIdx = i;
    } else if (
      b.role !== "empty" &&
      b.role !== "protected-empty" &&
      b.role !== "hidden-anchor"
    ) {
      break;
    }
  }
  const origLastCoverIdx = lastCoverIdx;
  if (lastCoverIdx >= 0) {
    const aiCoverOrigSet =
      aiAnalysis?.source === "ai"
        ? new Set(
            aiAnalysis.paragraphDecisions
              .filter((d) => d.role === "cover")
              .map((d) => d.index)
          )
        : null;
    const docMapCoverRange =
      aiAnalysis?.source === "ai" ? aiAnalysis.documentMap?.coverRange ?? null : null;
    for (
      let i = lastCoverIdx + 1;
      i < Math.min(initialBlocks.length, origLastCoverIdx + 12);
      i++
    ) {
      const b = initialBlocks[i];
      if (
        b.role === "empty" ||
        b.role === "protected-empty" ||
        b.role === "hidden-anchor"
      ) {
        continue;
      }
      const bTrim = b.text.trim();
      if (
        b.role === "toc-heading" ||
        b.role === "table" ||
        b.role === "cover-table" ||
        FRONT_MATTER_HEADING_RE.test(bTrim) ||
        BIB_HEADING_RE.test(bTrim) ||
        /^BAB\s+[IVXLCDM0-9]+\b/i.test(bTrim)
      ) {
        break;
      }
      const paraIndices = b.el.localName === "p" ? origParaIndicesMap?.get(b.el) ?? [] : [];
      const isAiCover =
        aiCoverOrigSet !== null &&
        paraIndices.some((idx) => aiCoverOrigSet.has(idx));
      const inDocMapCover =
        docMapCoverRange !== null &&
        paraIndices.some(
          (idx) => idx >= docMapCoverRange[0] && idx <= docMapCoverRange[1]
        );
      if (isAiCover || inDocMapCover || isCoverClosingParagraphText(b.text)) {
        lastCoverIdx = i;
        continue;
      }
      break;
    }
  }

  let aiBab1El: Element | null = null;
  if (
    aiAnalysis?.source === "ai" &&
    typeof aiAnalysis.bab1StartIndex === "number" &&
    origParaIndicesMap
  ) {
    for (let i = lastCoverIdx + 1; i < initialBlocks.length; i++) {
      const b = initialBlocks[i];
      if (
        b.el.localName === "p" &&
        (origParaIndicesMap.get(b.el) ?? []).includes(aiAnalysis.bab1StartIndex)
      ) {
        aiBab1El = b.el;
        break;
      }
    }
  }

  let mainStartEl: Element | null = null;
  if (pnCfg.mode === "kampus" && pnCfg.restartBodyAtOne) {
    let sawFrontMatterHeading = false;
    for (let i = lastCoverIdx + 1; i < initialBlocks.length; i++) {
      const b = initialBlocks[i];
      if (
        b.role === "toc-heading" ||
        b.role === "toc" ||
        b.role === "toc-entry" ||
        (b.role === "h1" &&
          /^(?:KATA\s+PENGANTAR|ABSTRAK|ABSTRACT|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|DAFTAR\b)/i.test(
            b.text
          ))
      ) {
        sawFrontMatterHeading = true;
      }
      if (b.role === "h1" && /^BAB\s+[IVXLCDM0-9]+\b/i.test(b.text)) {
        mainStartEl = b.el;
        break;
      }
    }
    if (!mainStartEl && aiBab1El) {
      mainStartEl = aiBab1El;
    }
    if (!mainStartEl && sawFrontMatterHeading) {
      for (let i = lastCoverIdx + 1; i < initialBlocks.length; i++) {
        const b = initialBlocks[i];
        if (
          b.role === "h1" &&
          /^(?:PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|RINGKASAN\s+EKSEKUTIF)\b/i.test(
            b.text
          )
        ) {
          mainStartEl = b.el;
          break;
        }
      }
    }
  }

  let twoColFrontEndEl: Element | null = null;
  if (
    rule.columns === 2 &&
    doc.getElementsByTagNameNS(W_NS, "sectPr").length === 1
  ) {
    let lastAbsIdx = -1;
    let lastPaperHdrIdx = -1;
    const scanLimit = Math.min(35, initialBlocks.length);
    for (let i = 0; i < scanLimit; i++) {
      const b = initialBlocks[i];
      if (b.role === "abstract-body" || b.role === "abstract-heading") {
        lastAbsIdx = i;
      } else if (b.role === "paper-header") {
        lastPaperHdrIdx = i;
      } else if (
        b.role === "h1" ||
        b.role === "h2" ||
        b.role === "toc-heading" ||
        b.role === "body"
      ) {
        break;
      }
    }
    const splitIdx = lastAbsIdx >= 0 ? lastAbsIdx : lastPaperHdrIdx;
    if (splitIdx >= 0) {
      const hasContentAfter = initialBlocks
        .slice(splitIdx + 1)
        .some(
          (b) =>
            b.role === "h1" ||
            b.role === "h2" ||
            b.role === "body" ||
            b.role === "list" ||
            b.role === "table"
        );
      if (hasContentAfter) {
        twoColFrontEndEl = initialBlocks[splitIdx].el;
      }
    }
  }

  // 1. Pasang section break Cover (jika preset Kampus atau Chicago)
  const coverEl = lastCoverIdx >= 0 ? initialBlocks[lastCoverIdx].el : null;
  if (
    coverEl &&
    (pnCfg.mode === "kampus" || (pnCfg.mode === "international" && pnCfg.suppressCover))
  ) {
    // Jika lastCoverIdx diperluas melewati baris penutup cover ("Tahun 202X"),
    // pindahkan sectPr portrait perantara yang mungkin terlanjur ada sebelumnya ke akhir coverEl.
    if (lastCoverIdx > origLastCoverIdx && origLastCoverIdx >= 0) {
      for (let i = origLastCoverIdx; i < lastCoverIdx; i++) {
        const cand = initialBlocks[i].el;
        if (cand.localName !== "p") continue;
        const candPPr = findDirectChild(cand, "pPr");
        const candSect = candPPr ? findDirectChild(candPPr, "sectPr") : null;
        if (candSect) {
          const candPgSz = findDirectChild(candSect, "pgSz");
          if (getWAttr(candPgSz, "orient") !== "landscape") {
            candPPr!.removeChild(candSect);
          }
        }
      }
    }

    const curChildren = getBodyChildren(body);
    const cIdx = curChildren.indexOf(coverEl);
    let nextNonEmptyIdx = cIdx + 1;
    while (
      nextNonEmptyIdx < curChildren.length &&
      curChildren[nextNonEmptyIdx].localName === "p" &&
      ((!getParagraphText(curChildren[nextNonEmptyIdx]) &&
        !hasParagraphDrawing(curChildren[nextNonEmptyIdx]) &&
        !hasParagraphMath(curChildren[nextNonEmptyIdx])) ||
        isHiddenTocAnchor(
          curChildren[nextNonEmptyIdx],
          getParagraphText(curChildren[nextNonEmptyIdx])
        ))
    ) {
      nextNonEmptyIdx++;
    }
    const alreadySplit =
      cIdx >= 0 && hasSectPrBetweenElements(curChildren, cIdx, nextNonEmptyIdx);
    if (!alreadySplit && cIdx >= 0) {
      if (coverEl.localName === "p") {
        ensureAttachedSectPr(doc, coverEl);
      } else {
        const afterEl = curChildren[cIdx + 1];
        if (
          afterEl &&
          afterEl.localName === "p" &&
          !getParagraphText(afterEl) &&
          !hasParagraphDrawing(afterEl) &&
          !hasParagraphMath(afterEl)
        ) {
          ensureAttachedSectPr(doc, afterEl);
        } else {
          const brP = doc.createElementNS(W_NS, "w:p");
          ensureAttachedSectPr(doc, brP);
          body.insertBefore(brP, afterEl ?? null);
        }
      }
    }
    if (cIdx >= 0) {
      for (let k = cIdx + 1; k < nextNonEmptyIdx; k++) {
        const spacer = curChildren[k];
        if (spacer.localName !== "p") continue;
        const spPPr = findDirectChild(spacer, "pPr");
        const spHasSect = Boolean(spPPr && findDirectChild(spPPr, "sectPr"));
        if (spHasSect) continue;
        if (
          !getParagraphText(spacer) &&
          !hasParagraphDrawing(spacer) &&
          !hasParagraphMath(spacer) &&
          !findDirectChild(spacer, "bookmarkStart")
        ) {
          body.removeChild(spacer);
        } else {
          stripPageBreakFromElement(spacer);
        }
      }
    }
  }

  // 2. Pasang section break sebelum BAB I (transisi Romawi -> Arab mulai 1)
  if (mainStartEl) {
    const curChildren = getBodyChildren(body);
    const mIdx = curChildren.indexOf(mainStartEl);
    if (mIdx > 0) {
      let prevNonEmptyIdx = mIdx - 1;
      while (
        prevNonEmptyIdx >= 0 &&
        curChildren[prevNonEmptyIdx].localName === "p" &&
        !getParagraphText(curChildren[prevNonEmptyIdx]) &&
        !hasParagraphDrawing(curChildren[prevNonEmptyIdx]) &&
        !hasParagraphMath(curChildren[prevNonEmptyIdx])
      ) {
        prevNonEmptyIdx--;
      }
      const scanStart = Math.max(0, prevNonEmptyIdx);
      const alreadySplit = hasSectPrBetweenElements(curChildren, scanStart, mIdx);
      if (!alreadySplit) {
        const prevDirect = curChildren[mIdx - 1];
        if (
          prevDirect &&
          prevDirect.localName === "p" &&
          !getParagraphText(prevDirect) &&
          !hasParagraphDrawing(prevDirect)
        ) {
          ensureAttachedSectPr(doc, prevDirect);
        } else if (prevDirect && prevDirect.localName === "p") {
          ensureAttachedSectPr(doc, prevDirect);
        } else {
          const sectP = doc.createElementNS(W_NS, "w:p");
          ensureAttachedSectPr(doc, sectP);
          body.insertBefore(sectP, mainStartEl);
        }
      }
      // Bersihkan page break / spacer kosong di antara sectPr dan mainStartEl
      const updatedChildren = getBodyChildren(body);
      const updatedMIdx = updatedChildren.indexOf(mainStartEl);
      for (let k = updatedMIdx - 1; k > scanStart; k--) {
        const cand = updatedChildren[k];
        if (!cand || cand.localName !== "p") break;
        const cPPr = findDirectChild(cand, "pPr");
        if (cPPr && findDirectChild(cPPr, "sectPr")) break;
        if (
          !getParagraphText(cand) &&
          !hasParagraphDrawing(cand) &&
          !hasParagraphMath(cand) &&
          !findDirectChild(cand, "bookmarkStart")
        ) {
          body.removeChild(cand);
        } else {
          stripPageBreakFromElement(cand);
        }
      }
    }
  }

  // 3. Pasang Section Break sebelum isi 2-kolom (IEEE / ACM / Sinta) — continuous dipindah ke Section 1
  if (twoColFrontEndEl) {
    const curChildren = getBodyChildren(body);
    const fIdx = curChildren.indexOf(twoColFrontEndEl);
    if (fIdx >= 0) {
      if (twoColFrontEndEl.localName === "p") {
        ensureAttachedSectPr(doc, twoColFrontEndEl);
      } else {
        const contP = doc.createElementNS(W_NS, "w:p");
        ensureAttachedSectPr(doc, contP);
        body.insertBefore(contP, curChildren[fIdx + 1] ?? null);
      }
      const nextSibling = curChildren[fIdx + 1];
      if (
        nextSibling &&
        nextSibling.localName === "p" &&
        !getParagraphText(nextSibling) &&
        !hasParagraphDrawing(nextSibling) &&
        hasExplicitPageBreak(nextSibling)
      ) {
        stripPageBreakFromElement(nextSibling);
      }
    }
  }

  // Pastikan <w:document> memiliki xmlns:r untuk headerReference / footerReference
  if (
    !doc.documentElement.getAttribute("xmlns:r") &&
    !doc.documentElement.getAttributeNS("http://www.w3.org/2000/xmlns/", "r")
  ) {
    doc.documentElement.setAttributeNS(
      "http://www.w3.org/2000/xmlns/",
      "xmlns:r",
      R_NS
    );
  }

  const blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const targetPaper = getEffectivePaperDims(rule);
  const isTwoColumn = rule.columns === 2;
  const colGapTwip = cmToTwip(rule.columnGapCm ?? 0.64);
  const sectionMaxWidthEmu: number[] = [];
  const sectionPrintableTwip: number[] = [];

  const relsFile = zip.file("word/_rels/document.xml.rels");
  const ctFile = zip.file("[Content_Types].xml");
  const partMgr = new OoxmlPartManager(
    zip,
    parser,
    serializer,
    relsFile ? await relsFile.async("text") : null,
    ctFile ? await ctFile.async("text") : null
  );

  const pnHalfPt = Math.round(rule.fontSizePt * 2);
  let kampusFrontFooterRid: string | null = null;
  let kampusBodyFooterRid: string | null = null;
  let intlHeaderRid: string | null = null;
  let stdFooterRid: string | null = null;

  let hasCoverSection = false;
  let seenFrontMatterSection = false;
  let seenMainBodySection = false;
  let seenIntlNumberedSection = false;
  let prevWasContinuous1Col = false;

  for (let s = 0; s < sectPrs.length; s++) {
    const sectPr = sectPrs[s];
    const secBlocks = blocks.filter((b) => b.sectionIndex === s);

    const hasCoverContent = secBlocks.some(
      (b) => b.role === "cover" || b.role === "cover-table"
    );
    const hasBodyOrChapter = secBlocks.some(
      (b) => b.role === "h1" || b.role === "h2" || b.role === "body"
    );
    const hasBabH1 = secBlocks.some(
      (b) =>
        b.el === aiBab1El ||
        (b.role === "h1" && /^BAB\s+[IVXLCDM0-9]+\b/i.test(b.text))
    );
    const isCoverSec = s === 0 && hasCoverContent && !hasBodyOrChapter;
    if (isCoverSec) hasCoverSection = true;
    const isContinuous1ColSec =
      isTwoColumn &&
      sectPrs.length > 1 &&
      s === 0 &&
      !secBlocks.some((b) => b.role === "h1" || b.role === "h2" || b.role === "body");
    const hasFutureBabSection = blocks.some(
      (b) =>
        b.sectionIndex > s &&
        (b.el === aiBab1El ||
          (b.role === "h1" && /^BAB\s+[IVXLCDM0-9]+\b/i.test(b.text)))
    );
    const isFrontSec =
      pnCfg.mode === "kampus" &&
      !isCoverSec &&
      !seenMainBodySection &&
      !hasBabH1 &&
      (hasFutureBabSection ||
        secBlocks.some(
          (b) =>
            b.role === "toc" ||
            b.role === "toc-entry" ||
            b.role === "toc-heading" ||
            /^(?:LEMBAR|HALAMAN|SURAT|KATA\s+PENGANTAR|ABSTRAK|ABSTRACT|DAFTAR)\b/i.test(
              b.text
            )
        ));

    const syncedSec = syncSectionPaperAndMargins(doc, sectPr, rule, targetPaper, true);
    const sectW = syncedSec.sectW;
    const leftTwip = syncedSec.leftTwip;
    const rightTwip = syncedSec.rightTwip;

    const targetCols =
      isCoverSec || isContinuous1ColSec || isFrontSec ? 1 : rule.columns;
    const cols = getOrCreateOrderedChild(doc, sectPr, "cols", SECTPR_SEQUENCE);
    setWAttr(cols, "num", String(targetCols));
    setWAttr(cols, "space", String(colGapTwip));
    if (prevWasContinuous1Col && targetCols === 2) {
      const tp = getOrCreateOrderedChild(doc, sectPr, "type", SECTPR_SEQUENCE);
      setWAttr(tp, "val", "continuous");
    } else if (isContinuous1ColSec) {
      removeDirectChildren(sectPr, "type");
    }
    prevWasContinuous1Col = isContinuous1ColSec;

    const colPrintableTwip =
      targetCols === 2
        ? Math.max(2400, Math.floor((sectW - leftTwip - rightTwip - colGapTwip) / 2))
        : Math.max(3600, sectW - leftTwip - rightTwip);
    sectionPrintableTwip.push(colPrintableTwip);
    sectionMaxWidthEmu.push(colPrintableTwip * 635);

    const attachRef = (kind: "header" | "footer", rId: string) => {
      const ref = doc.createElementNS(
        W_NS,
        kind === "header" ? "w:headerReference" : "w:footerReference"
      );
      setWAttr(ref, "type", "default");
      ref.setAttributeNS(R_NS, "r:id", rId);
      sectPr.appendChild(ref);
    };

    if (pnCfg.mode === "kampus") {
      removeDirectChildren(sectPr, "headerReference");
      removeDirectChildren(sectPr, "footerReference");
      if (isCoverSec) {
        const coverPnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(coverPnt, "fmt", "lowerRoman");
        setWAttr(coverPnt, "start", "1");
        getOrCreateOrderedChild(doc, sectPr, "titlePg", SECTPR_SEQUENCE);
      } else if (isFrontSec) {
        removeDirectChildren(sectPr, "titlePg");
        if (!kampusFrontFooterRid) {
          kampusFrontFooterRid = partMgr.createPagePart(
            "footer",
            rule.fontFamily,
            pnHalfPt,
            "center",
            {
              fieldSwitch: " PAGE \\* roman ",
              cachedText: hasCoverSection ? "ii" : "i",
            }
          );
        }
        attachRef("footer", kampusFrontFooterRid);
        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "lowerRoman");
        if (!seenFrontMatterSection) {
          setWAttr(pnt, "start", hasCoverSection ? "2" : "1");
          seenFrontMatterSection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      } else {
        removeDirectChildren(sectPr, "titlePg");
        if (!kampusBodyFooterRid) {
          kampusBodyFooterRid = partMgr.createPagePart(
            "footer",
            rule.fontFamily,
            pnHalfPt,
            "center"
          );
        }
        attachRef("footer", kampusBodyFooterRid);
        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "decimal");
        if (!seenMainBodySection) {
          setWAttr(pnt, "start", "1");
          seenMainBodySection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      }
    } else if (pnCfg.mode === "international") {
      const existingHdrRefs = findDirectChildren(sectPr, "headerReference");
      const hasRunningHeadHeader = existingHdrRefs.some((ref) => {
        const rId = ref.getAttributeNS(R_NS, "id") ?? ref.getAttribute("r:id") ?? "";
        const target = initialPageSummary.relMap.get(rId);
        const meta = target ? initialPageSummary.partMeta.get(target) : undefined;
        return Boolean(meta && meta.hasPageField && meta.hasRunningText);
      });

      removeDirectChildren(sectPr, "footerReference");
      if (isCoverSec && pnCfg.suppressCover) {
        removeDirectChildren(sectPr, "headerReference");
        removeDirectChildren(sectPr, "pgNumType");
        getOrCreateOrderedChild(doc, sectPr, "titlePg", SECTPR_SEQUENCE);
      } else {
        removeDirectChildren(sectPr, "titlePg");
        if (!hasRunningHeadHeader) {
          removeDirectChildren(sectPr, "headerReference");
          if (!intlHeaderRid) {
            intlHeaderRid = partMgr.createPagePart(
              "header",
              rule.fontFamily,
              pnHalfPt,
              "right"
            );
          }
          attachRef("header", intlHeaderRid);
        }
        const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
        setWAttr(pnt, "fmt", "decimal");
        if (!seenIntlNumberedSection) {
          setWAttr(pnt, "start", "1");
          seenIntlNumberedSection = true;
        } else {
          removeWAttr(pnt, "start");
        }
      }
    } else if (!initialPageSummary.hasPageNumbers) {
      removeDirectChildren(sectPr, "footerReference");
      if (!stdFooterRid) {
        stdFooterRid = partMgr.createPagePart(
          "footer",
          rule.fontFamily,
          pnHalfPt,
          "center"
        );
      }
      attachRef("footer", stdFooterRid);
      const pnt = getOrCreateOrderedChild(doc, sectPr, "pgNumType", SECTPR_SEQUENCE);
      setWAttr(pnt, "fmt", "decimal");
      if (s === 0) {
        setWAttr(pnt, "start", "1");
      } else {
        removeWAttr(pnt, "start");
      }
    }

    sortChildrenBySequence(sectPr, SECTPR_SEQUENCE);
  }

  partMgr.pruneUnusedParts(doc);
  partMgr.commit();
  return { blocks, sectionMaxWidthEmu, sectionPrintableTwip };
}

export type ProcessingMode = "standard" | "ai";

export interface AutoFixStats {
  mode: ProcessingMode;
  headingStructureCount: number;
  pageBreakCount: number;
  numberingFixCount: number;
  typoFixedCount: number;
  foreignItalicCount: number;
  appliedStructureCount?: number;
  appliedPageBreakCount?: number;
  appliedPatchCount?: number;
  appliedItalicCount?: number;
  appliedPatches?: Array<AiTextPatch & { index: number }>;
  remainingEditorialWarnings?: AiEditorialWarning[];
}

const FOREIGN_BOILERPLATE_ZONE_START_RE =
  /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+)?)?|KATA\s+PENGANTAR|UCAPAN\s+TERIMA\s+KASIH|MOTTO(?:\s+(?:DAN|&)\s+PERSEMBAHAN)?|PERSEMBAHAN|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN|PUSTAKA)|TABLE\s+OF\s+CONTENTS|REFERENCES|WORKS\s+CITED|BIBLIOGRAPHY)\b/i;

const FOREIGN_BODY_RESUME_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|INTISARI|ABSTRACT|ABSTRAK|SYSTEM\s+REQUEST|TINJAUAN\s+PUSTAKA|METODOLOGI|HASIL\s+DAN\s+PEMBAHASAN|PEMBAHASAN|KESIMPULAN|PENUTUP|LAMPIRAN\b)/i;

function isForeignTermBlockRoleEligible(blk: ClassifiedBlock): boolean {
  return (
    blk.role === "body" ||
    blk.role === "list" ||
    blk.role === "caption" ||
    blk.role === "caption-cont" ||
    (blk.role === "abstract-body" && !isParagraphPredominantlyEnglish(blk.text))
  );
}

function collectForeignEligibleBlocks(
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

function detectDominantBodyLanguage(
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

function shouldCheckForeignTerms(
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

const AI_BLUEPRINT_PROTECTED_ROLES = new Set<BlockRole>([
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

function mapAiBlueprintToBlockRole(aiRole: AiBlueprintRole): BlockRole | null {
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

function collectAiParagraphDecisionsForElement(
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
function applyTextPatchesToRuns(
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

function applyMechanicalTextDiffToRuns(p: Element, proposedText: string): boolean {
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

const BAB_ROMAN_NUMERALS: ReadonlyArray<[number, string]> = [
  [10, "X"],
  [9, "IX"],
  [5, "V"],
  [4, "IV"],
  [1, "I"],
];

function integerToUpperRoman(num: number): string {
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

const ARABIC_BAB_REF_RE =
  /\b(bab)([ \u00A0]+)(0?[1-9]|1\d|20)(?!\.\d)\b(?:([ \u00A0]*[-\u2013\u2014][ \u00A0]*)(0?[1-9]|1\d|20)(?!\.\d)\b)?(?![ \u00A0]*[-\u2013\u2014][ \u00A0]*\d)/gi;

function isMonospaceOrMathRun(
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

function isExternalHyperlinkRun(r: Element): boolean {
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

function normalizeArabicBabToRomanInRuns(
  p: Element,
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

  let changed = false;
  for (const tNodes of segments) {
    if (tNodes.length === 0) continue;
    const rawTexts = tNodes.map((t) => t.textContent ?? "");
    const segText = rawTexts.join("");
    if (!/\bbab\b/i.test(segText)) continue;

    ARABIC_BAB_REF_RE.lastIndex = 0;
    const replacements: Array<{
      babStart: number;
      babEnd: number;
      d1Start: number;
      d1End: number;
      roman1: string;
      d2Start?: number;
      d2End?: number;
      roman2?: string;
    }> = [];

    let m: RegExpExecArray | null;
    while ((m = ARABIC_BAB_REF_RE.exec(segText)) !== null) {
      const babWord = m[1];
      const gap = m[2];
      const num1Str = m[3];
      const roman1 = integerToUpperRoman(Number(num1Str));
      if (!roman1) continue;

      const babStart = m.index;
      const babEnd = babStart + babWord.length;
      const d1Start = babEnd + gap.length;
      const d1End = d1Start + num1Str.length;

      const dashStr = m[4];
      const num2Str = m[5];
      if (dashStr !== undefined && num2Str !== undefined) {
        const roman2 = integerToUpperRoman(Number(num2Str));
        if (!roman2) continue;
        const d2Start = d1End + dashStr.length;
        const d2End = d2Start + num2Str.length;
        replacements.push({ babStart, babEnd, d1Start, d1End, roman1, d2Start, d2End, roman2 });
      } else {
        replacements.push({ babStart, babEnd, d1Start, d1End, roman1 });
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
          outBuffers[slots[i].nodeIdx] += rep.roman1;
          continue;
        }
        if (i > rep.d1Start && i < rep.d1End) {
          continue;
        }
        if (rep.d2Start !== undefined && rep.d2End !== undefined && rep.roman2) {
          if (i === rep.d2Start) {
            outBuffers[slots[i].nodeIdx] += rep.roman2;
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

function normalizeArabicBabToRomanInTable(
  tbl: Element,
  styleCtx: ResolvedStyleContext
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
      normalizeArabicBabToRomanInRuns(cp, {
        allowHyperlink: true,
        styleCtx,
      })
    ) {
      changed = true;
    }
  }
  return changed;
}

function cleanStrayBodyPunctuationInRuns(p: Element): boolean {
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

const AI_MUTABLE_SOURCE_ROLES = new Set<BlockRole>([
  "body",
  "list",
  "h1",
  "h2",
  "h3",
  "caption",
]);

const AI_ROLE_PROTECTED_TEXT_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|DAFTAR\s+(?:PUSTAKA|ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS|LEMBAR\s+(?:PENGESAHAN|PERSETUJUAN)|HALAMAN\s+(?:PENGESAHAN|PERSETUJUAN)|KATA\s+PENGANTAR|ABSTRAK\b|ABSTRACT\b)/i;

function applyAiBlueprintDirectives(
  blocks: ClassifiedBlock[],
  origParaIndicesMap: WeakMap<Element, number[]>,
  aiAnalysis: AiDocumentAnalysis,
  aiSpecialRoleMap: WeakMap<Element, AiBlueprintRole>,
  aiDecisionByEl: WeakMap<Element, AiParagraphItalicDecision>
): number {
  if (aiAnalysis.source !== "ai") return 0;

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
  const docMap = aiAnalysis.documentMap;
  const chapterIndexSet = new Set(docMap?.chapterIndices ?? []);
  const inOrigRange = (range: [number, number] | null | undefined, indices: number[]) =>
    Boolean(range && indices.some((idx) => idx >= range[0] && idx <= range[1]));
  const matchesOrigIndex = (targetIdx: number | null | undefined, indices: number[]) =>
    typeof targetIdx === "number" && indices.includes(targetIdx);

  for (const blk of blocks) {
    if (blk.el.localName !== "p") continue;
    const dec = collectAiParagraphDecisionsForElement(
      blk.el,
      origParaIndicesMap,
      decisionByIdx
    );
    if (dec) aiDecisionByEl.set(blk.el, dec);

    const trimmed = blk.text.trim();
    const origIndices = origParaIndicesMap.get(blk.el) ?? [];
    const hasProtectedMedia =
      hasParagraphDrawing(blk.el) ||
      hasParagraphMath(blk.el) ||
      hasTextboxContent(blk.el);

    if (
      !hasProtectedMedia &&
      trimmed &&
      inOrigRange(docMap?.coverRange, origIndices) &&
      !dec?.role
    ) {
      aiSpecialRoleMap.set(blk.el, "cover");
      if (blk.role !== "cover" && blk.role !== "cover-table") {
        blk.role = "cover";
      }
      headingStructureCount++;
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
        blk.role = "toc-heading";
        aiSpecialRoleMap.set(blk.el, "front_matter_title");
        headingStructureCount++;
      } else if (
        blk.role !== "toc-entry" &&
        blk.role !== "toc" &&
        !/^TOC\d*$/i.test(blk.pStyleVal)
      ) {
        aiSpecialRoleMap.set(blk.el, "toc");
        blk.role = "toc";
        headingStructureCount++;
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

    if (
      blk.role === "toc-entry" ||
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
      if (blk.role !== "bibliography") {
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

    if (
      (isProtectedTopHeadingText(trimmed) && trimmed.length <= 120) ||
      origApplyHeadingLevel > 0 ||
      hasDocMapHeadingSignal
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

    if (dec?.role) {
      if (dec.role === "skip") {
        aiSpecialRoleMap.set(blk.el, "skip");
        continue;
      }
      if (dec.role === "cover" || dec.role === "toc" || dec.role === "code") {
        if (trimmed.length <= 140) {
          aiSpecialRoleMap.set(blk.el, dec.role);
          headingStructureCount++;
        }
        continue;
      }

      const mapped = mapAiBlueprintToBlockRole(dec.role);
      const prevRole = blk.role;
      const isHeadingTarget =
        dec.role === "heading1" ||
        dec.role === "heading2" ||
        dec.role === "heading3" ||
        dec.role === "heading4" ||
        dec.role === "front_matter_title";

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
      continue;
    }

    // Dukungan kompatibilitas mundur untuk roleSuggestions
    if (origIndices.length === 1) {
      const suggestion = suggestionByIdx.get(origIndices[0]);
      if (
        suggestion &&
        AI_MUTABLE_SOURCE_ROLES.has(blk.role) &&
        !AI_ROLE_PROTECTED_TEXT_RE.test(trimmed) &&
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

const COMPACT_SHEET_HEADING_RE =
  /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|JUDUL)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?)\b/i;

/**
 * Verifikator deterministik pasca-AI: menjaga invarian keras OOXML agar keputusan AI
 * tidak pernah menyebabkan page break ganda, salah tempat sectPr cover, sub-label Daftar Pustaka
 * dipromosikan menjadi Heading1, heading/judul front-matter kehilangan Heading1+centering,
 * atau gangguan halaman pengesahan/landscape/media & EYD pada zona terlarang.
 */
export function verifyAndConstrainAiBlueprint(
  blocks: ClassifiedBlock[],
  origParaIndicesMap: WeakMap<Element, number[]>,
  aiAnalysis: AiDocumentAnalysis,
  rule: FormatRule,
  aiSpecialRoleMap: WeakMap<Element, AiBlueprintRole>,
  aiDecisionByEl: WeakMap<Element, AiParagraphItalicDecision>
): void {
  if (aiAnalysis.source !== "ai") return;

  const emptyRemovedSet = new Set<Element>();
  const docMap = aiAnalysis.documentMap;
  const coverRange = docMap?.coverRange ?? null;
  let inCompactSheet = false;
  let inBibliographyZone = false;

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const blk = blocks[bIdx];
    if (blk.el.localName !== "p") continue;

    const trimmed = blk.text.trim();
    if (!trimmed) continue;

    const origIndices = origParaIndicesMap.get(blk.el) ?? [];
    const aiDec = aiDecisionByEl.get(blk.el);
    const hasProtectedMedia =
      hasParagraphDrawing(blk.el) ||
      hasParagraphMath(blk.el) ||
      hasTextboxContent(blk.el);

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
    if ((inBibliographyZone || isRefStyledPara) && !isBibHeadingParagraph && !exitsBibToPostSection) {
      inBibliographyZone = true;
      if (!/^Catatan\s*:/i.test(trimmed)) {
        blk.role = "bibliography";
      }
      aiSpecialRoleMap.delete(blk.el);
      if (aiDec) {
        aiDec.role = "bibliography";
        aiDec.pageBreakBefore = false;
        aiDec.alignment = "left";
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
    if (isProtectedHeading) {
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
        if (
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

    // 4. Proteksi baris isi/tanda tangan LEMBAR PENGESAHAN / PERNYATAAN agar tidak dipaksa menjadi H1
    if (inCompactSheet && !isCompactStart && blk.role === "h1") {
      blk.role = "body";
      aiSpecialRoleMap.delete(blk.el);
    }
  }
}

function buildHybridForeignFinder(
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

  // Pada paragraf caption (Gambar/Tabel), hindari heuristik klausa lokal yang terlalu agresif
  // kecuali istilah teknis asing eksplisit memang diberikan AI.
  const opts: HybridForeignOptions = {
    aiAuthoritative: dominantLanguage === "en" || hasExplicitDecision || isCaption,
    aiProperNouns: aiAnalysis.detectedProperNouns,
    aiItalicTerms: effectiveItalicTerms,
    aiExcludeTerms: dominantLanguage === "en" ? [] : aiExcludeTerms,
  };
  return (text: string) => findForeignSpans(text, opts);
}

/**
 * Self-Healing XML Verifier universal pasca-generasi sebelum XML ditulis ke ZIP .docx:
 * 1. Menjamin word/styles.xml sinkron dengan preset/template aktif (lineSpacing, spaceAfter, firstLine, H1 align/size).
 * 2. Menjaga layout <w:cols> multi-kolom (IEEE/ACM 2-kolom) & melarang lowerRoman pada artikel tunggal non-Roman.
 * 3. Memastikan tidak ada pageBreakBefore ganda setelah sectPr/br=page & tidak ada Heading1/pageBreakBefore di zona Daftar Pustaka.
 * 4. Menjaga urutan skema PPR_SEQUENCE dan SECTPR_SEQUENCE ISO/IEC 29500.
 */
export function verifyAndHealDocxXml(
  doc: Document,
  stylesDoc: Document | null,
  rule: FormatRule,
  options?: { autoCorrect?: boolean; mode?: ProcessingMode | "legacy" }
): void {
  const autoCorrect = options?.autoCorrect ?? rule.autoCorrectStructure !== false;
  if (!autoCorrect) return;

  const isStandardMode = options?.mode === "standard";
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) return;

  // 1. Pastikan style Normal & Heading1 pada styles.xml mematuhi constraint preset / template aktif
  if (stylesDoc) {
    const lineTwip = Math.round(rule.lineSpacing * 240);
    const spaceAfterTwip = Math.round(rule.spaceAfterPt * 20);
    const firstLineTwip = cmToTwip(rule.firstLineIndentCm);
    const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
    const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
    for (let i = 0; i < styles.length; i++) {
      const st = styles[i];
      const sid = getWAttr(st, "styleId");
      if (sid === "Normal") {
        const pPr = getOrCreateOrderedChild(stylesDoc, st, "pPr", STYLE_SEQUENCE);
        setSpacing(stylesDoc, pPr, lineTwip, 0, spaceAfterTwip);
        setIndent(stylesDoc, pPr, { left: 0, firstLine: firstLineTwip });
        setAlignment(stylesDoc, pPr, rule.justifyBody ? "both" : "left");
        sortChildrenBySequence(pPr, PPR_SEQUENCE);
      } else if (sid === "Heading1") {
        const pPr = getOrCreateOrderedChild(stylesDoc, st, "pPr", STYLE_SEQUENCE);
        const rPr = getOrCreateOrderedChild(stylesDoc, st, "rPr", STYLE_SEQUENCE);
        setAlignment(stylesDoc, pPr, rule.headings.h1Center ? "center" : "left");
        const sz = getOrCreateOrderedChild(stylesDoc, rPr, "sz", RPR_SEQUENCE);
        setWAttr(sz, "val", String(h1HalfPt));
        const szCs = getOrCreateOrderedChild(stylesDoc, rPr, "szCs", RPR_SEQUENCE);
        setWAttr(szCs, "val", String(h1HalfPt));
        sortChildrenBySequence(pPr, PPR_SEQUENCE);
        sortChildrenBySequence(rPr, RPR_SEQUENCE);
      }
    }
  }

  // 2. Validasi seluruh <w:sectPr>: jaga kolom multi-kolom & cegah Roman spurious di artikel non-Roman
  const sectPrs = Array.from(doc.getElementsByTagNameNS(W_NS, "sectPr"));
  const pnCfg = resolvePageNumberingMode(rule);
  const colGapTwip = cmToTwip(rule.columnGapCm ?? 0.64);
  for (let sIdx = 0; sIdx < sectPrs.length; sIdx++) {
    const sp = sectPrs[sIdx];
    const isLastBodySect = sIdx === sectPrs.length - 1;
    if (isLastBodySect && rule.columns === 2) {
      const cols = getOrCreateOrderedChild(doc, sp, "cols", SECTPR_SEQUENCE);
      setWAttr(cols, "num", "2");
      if (!getWAttr(cols, "space")) {
        setWAttr(cols, "space", String(colGapTwip));
      }
    }
    if (!pnCfg.frontMatterRoman && rule.hasCoverPage === false) {
      const pnt = findDirectChild(sp, "pgNumType");
      if (pnt && getWAttr(pnt, "fmt") === "lowerRoman") {
        setWAttr(pnt, "fmt", "decimal");
      }
    }
    sortChildrenBySequence(sp, SECTPR_SEQUENCE);
  }

  // 3. Validasi direct children <w:p> pada <w:body>: zona Bibliography & cegah double page break
  let inBibZone = false;
  let prevEndedWithBreak = false;
  for (const child of Array.from(body.childNodes)) {
    if (child.nodeType !== 1) continue;
    const el = child as Element;
    if (el.localName === "tbl") {
      prevEndedWithBreak = false;
      continue;
    }
    if (el.localName !== "p") continue;

    const pPr = findDirectChild(el, "pPr");
    const pStyleVal = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    const txt = getParagraphText(el).trim();
    const isBibHeading = BIB_HEADING_RE.test(txt);
    const exitsBib =
      /^LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?\b/i.test(txt) ||
      /^APPENDIX(?:\s+(?:[A-Z]|\d+))?\b/i.test(txt) ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(txt) ||
      /^(?:BIOGRAFI\s+PENULIS|RIWAYAT\s+HIDUP|AUTHOR\s+BIOGRAPHY)\b/i.test(txt);

    if (exitsBib) {
      inBibZone = false;
    }

    if (pPr && !isStandardMode && prevEndedWithBreak && findDirectChild(pPr, "pageBreakBefore")) {
      removeDirectChildren(pPr, "pageBreakBefore");
    }

    if (inBibZone && !isBibHeading && !exitsBib && txt.length > 0 && pPr) {
      if (/^heading\s*1$/i.test(pStyleVal)) {
        clearHeadingStyle(pPr);
      }
      if (findDirectChild(pPr, "pageBreakBefore")) {
        removeDirectChildren(pPr, "pageBreakBefore");
      }
    }

    if (pPr) {
      sortChildrenBySequence(pPr, PPR_SEQUENCE);
    }

    if (isBibHeading) {
      inBibZone = true;
    }

    const hasSect = Boolean(pPr && findDirectChild(pPr, "sectPr"));
    let hasBrPage = false;
    for (const r of getParagraphVisibleRuns(el)) {
      if (findDirectChildren(r, "br").some((br) => getWAttr(br, "type") === "page")) {
        hasBrPage = true;
        break;
      }
    }
    const hasMediaOrMath =
      hasParagraphDrawing(el) || hasParagraphMath(el) || hasTextboxContent(el);
    if (hasSect || hasBrPage) {
      prevEndedWithBreak = true;
    } else if (txt.length > 0 || hasMediaOrMath) {
      prevEndedWithBreak = false;
    }
  }
}

export async function classifyDocxBlocksForAnalysis(
  file: Blob,
  rule: FormatRule
): Promise<ClassifiedBlock[]> {
  const zip = await JSZip.loadAsync(await file.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (!docFile) return [];

  const parser = new DOMParser();
  const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
  if (doc.getElementsByTagName("parsererror").length > 0) return [];

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) return [];

  const stylesFile = zip.file("word/styles.xml");
  const stylesDoc = stylesFile
    ? parser.parseFromString(await stylesFile.async("text"), "application/xml")
    : null;
  const themeFile = zip.file("word/theme/theme1.xml");
  const themeDoc = themeFile
    ? parser.parseFromString(await themeFile.async("text"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc, themeDoc);
  const numberingFile = zip.file("word/numbering.xml");
  const numberingDoc = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const bulletNumKeys = parseBulletNumKeys(numberingDoc);

  return getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
}

export async function auditDocx(
  file: File,
  rule: FormatRule,
  options?: { aiAnalysis?: AiDocumentAnalysis; mode?: ProcessingMode }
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
  const themeFile = zip.file("word/theme/theme1.xml");
  const themeDoc = themeFile
    ? parser.parseFromString(await themeFile.async("text"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc, themeDoc);
  const numberingFile = zip.file("word/numbering.xml");
  const numberingDoc = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const bulletNumKeys = parseBulletNumKeys(numberingDoc);
  const numberingMap = parseNumberingMap(numberingDoc);

  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) {
    throw new Error("Struktur <w:body> tidak ditemukan pada word/document.xml.");
  }

  const auditDirectParaIndexMap = new Map<Element, number>();
  findDirectChildren(body, "p").forEach((pEl, idx) =>
    auditDirectParaIndexMap.set(pEl, idx)
  );

  const issues: AuditIssue[] = [];
  const totalChecks = 9;
  let passedChecks = 0;

  const isStrictTemplateMode = rule.autoCorrectStructure === false;
  const auditAutoCorrect = !isStrictTemplateMode;
  const sectPrs = doc.getElementsByTagNameNS(W_NS, "sectPr");
  const lastSect = sectPrs.length > 0 ? sectPrs[sectPrs.length - 1] : null;
  const tol = rule.toleranceCm ?? 0.2;
  const secLayoutAutoFixable = auditAutoCorrect || sectPrs.length <= 1;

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
      autoFixable: isStrictTemplateMode && sectPrs.length > 1 ? false : secLayoutAutoFixable,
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

  const marginMatchesRule = (section: Element) => {
    const sectionMargins = findDirectChild(section, "pgMar");
    if (!sectionMargins) return false;
    return (
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "top") ?? 0)) - rule.marginsCm.top) <= tol &&
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "bottom") ?? 0)) - rule.marginsCm.bottom) <= tol &&
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "left") ?? 0)) - rule.marginsCm.left) <= tol &&
      Math.abs(twipToCm(Number(getWAttr(sectionMargins, "right") ?? 0)) - rule.marginsCm.right) <= tol
    );
  };
  const marginOk =
    (isStrictTemplateMode && sectPrs.length > 1) ||
    (sectPrs.length > 1
      ? Array.from(sectPrs).some(marginMatchesRule)
      : detectedMarginsCm !== null &&
        Math.abs(detectedMarginsCm.top - rule.marginsCm.top) <= tol &&
        Math.abs(detectedMarginsCm.bottom - rule.marginsCm.bottom) <= tol &&
        Math.abs(detectedMarginsCm.left - rule.marginsCm.left) <= tol &&
        Math.abs(detectedMarginsCm.right - rule.marginsCm.right) <= tol);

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
      autoFixable: secLayoutAutoFixable,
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
      autoFixable: auditAutoCorrect,
    });
  }

  // Klasifikasi seluruh blok dokumen menggunakan classifier yang sama dengan autoFixDocx
  const blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  const pageNumberAudit = await inspectDocumentPageNumbers(zip, doc, parser);

  // 4 & 5. Font Family, Ukuran Font Isi, & Warna Teks
  const fontCounts = new Map<string, number>();
  const bodySizeCounts = new Map<number, number>();
  let nonBlackRuns = 0;
  let themeOverrideRuns = 0;

  const allowedH1Color = (rule.headings.h1Color ?? "000000").toUpperCase();

  for (const blk of blocks) {
    const strictTypographyRole =
      blk.role === "body" ||
      blk.role === "list" ||
      blk.role === "h1" ||
      blk.role === "h2" ||
      blk.role === "h3" ||
      blk.role === "h4" ||
      blk.role === "caption" ||
      blk.role === "caption-cont" ||
      (blk.role === "table" && isStrictDataTable(blk.el));
    if (
      isStrictTemplateMode &&
      blk.role === "table" &&
      !isStrictDataTable(blk.el)
    ) {
      continue;
    }
    if (
      blk.role === "hidden-anchor" ||
      blk.role === "cover" ||
      blk.role === "cover-table" ||
      blk.role === "empty" ||
      blk.role === "protected-empty" ||
      blk.role === "pdf-page-artifact" ||
      blk.role === "code" ||
      blk.role === "equation" ||
      blk.role === "signature" ||
      (isStrictTemplateMode && !strictTypographyRole)
    ) {
      continue;
    }

    const inspectParagraphRuns = (
      p: Element,
      isH1: boolean,
      isBodyLike: boolean,
      auditNonBlackColor: boolean
    ) => {
      const pPr = findDirectChild(p, "pPr");
      const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
      const pStyle = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? blk.pStyleVal;
      for (const r of getParagraphVisibleRuns(p)) {
        if (!getRunText(r).trim()) continue;
        if (isHyperlinkRun(r)) continue;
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
        const isExpectedH1Col =
          !isStrictTemplateMode && isH1 && upCol === allowedH1Color;
        if (
          auditNonBlackColor &&
          !isBlackOrAuto &&
          !isExpectedH1Col &&
          upCol !== "FFFFFF"
        ) {
          nonBlackRuns++;
        }
      }
    };

    if (blk.role === "table" || blk.role === "layout-table") {
      const ps = blk.el.getElementsByTagNameNS(W_NS, "p");
      for (let pi = 0; pi < ps.length; pi++) {
        inspectParagraphRuns(ps[pi], false, false, true);
      }
    } else if (blk.el.localName === "p") {
      const strictBlackColorRole =
        blk.role === "list" ||
        blk.role === "h1" ||
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "caption" ||
        blk.role === "caption-cont";
      inspectParagraphRuns(
        blk.el,
        blk.role === "h1" || blk.role === "toc-heading" || blk.role === "paper-header",
        blk.role === "body" || blk.role === "list",
        !isStrictTemplateMode || strictBlackColorRole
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
  let auditCurrentSectionLeftIndent = 0;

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
      if (!isStrictTemplateMode) {
        emptyStreak++;
        if (emptyStreak >= 2) {
          excessEmptyParagraphs++;
        }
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
      blk.role === "equation" ||
      blk.role === "media"
    ) {
      if (blk.role !== "hidden-anchor" && blk.role !== "protected-empty") {
        auditPrevWasHeading = false;
      } else if (blk.role === "protected-empty" && hasParagraphMath(blk.el)) {
        auditPrevWasHeading = false;
      }
      continue;
    }

    nonEmptyCount++;

    const pPr = findDirectChild(blk.el, "pPr");
    const jcRaw = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val");
    const jcEff = jcRaw || resolveStyleProp(styleCtx, blk.pStyleVal, "jc") || "left";
    const sp = pPr ? findDirectChild(pPr, "spacing") : null;
    const effSizePt =
      resolveStyleProp(styleCtx, blk.pStyleVal, "sizePt") ?? styleCtx.defaultSizePt;
    const effSpacing =
      computeLineSpacingFromElement(sp, effSizePt) ??
      resolveStyleProp(styleCtx, blk.pStyleVal, "lineSpacing") ??
      styleCtx.defaultLineSpacing;

    if (blk.role === "body" || (!isStrictTemplateMode && blk.role === "list")) {
      spCounts.set(effSpacing, (spCounts.get(effSpacing) ?? 0) + 1);
    }

    if (
      blk.role === "h1" ||
      blk.role === "h2" ||
      blk.role === "h3" ||
      blk.role === "h4" ||
      blk.role === "h5" ||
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
          : blk.role === "h5"
          ? 5
          : 1;
      const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
      if (blk.role === "h1" || blk.role === "toc-heading") {
        auditCurrentSectionLeftIndent = 0;
      } else if (blk.role === "h2") {
        auditCurrentSectionLeftIndent = headingIndent.visualLeftTwip;
      } else if (blk.role === "h3" || blk.role === "h4" || blk.role === "h5") {
        auditCurrentSectionLeftIndent = rule.headings.indentBodyUnderSubheadings
          ? headingIndent.leftTwip
          : headingIndent.visualLeftTwip;
      }

      if (blk.role === "h1" || blk.role === "toc-heading") headingCounts.h1++;
      else if (blk.role === "h2") headingCounts.h2++;
      else if (blk.role === "h3") headingCounts.h3++;
      else if (blk.role === "h4" || blk.role === "h5") headingCounts.h4++;

      // Cek lompatan level heading (docx-style-auditor: H1 -> H3)
      if (
        !isStrictTemplateMode &&
        lastHeadingLevel !== null &&
        hNum - lastHeadingLevel >= 2
      ) {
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
      const isApaCap = hasApaCaption(rule);
      const isH3Italic = hasH3Italic(rule);

      let hasHeadingProblem = false;
      const hIndEl = pPr ? findDirectChild(pPr, "ind") : null;
      const hFirstLineTwip = Number(getWAttr(hIndEl, "firstLine") ?? 0);
      const hasForbiddenFirstLine =
        isApaCap && hNum >= 4
          ? Math.abs(hFirstLineTwip - cmToTwip(rule.firstLineIndentCm || 1.27)) > 85
          : hFirstLineTwip > 60;
      if (blk.role === "h1" || blk.role === "toc-heading") {
        const expectedJc = rule.headings.h1Center ? "center" : "left";
        const expectedBold = rule.headings.h1Bold !== false;
        const badCase =
          rule.headings.h1Uppercase === true && blk.text !== blk.text.toUpperCase();
        const badAlign = jcEff !== expectedJc;
        const badSize =
          firstRunEff !== null && Math.abs(firstRunEff.sizePt - rule.headings.h1Pt) > 0.5;
        const badBold = isBold !== expectedBold;
        if (badCase || badAlign || badSize || badBold || hasForbiddenFirstLine) {
          hasHeadingProblem = true;
        }
      } else if (
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "h5"
      ) {
        const targetPt = blk.role === "h2" ? rule.headings.h2Pt : rule.headings.h3Pt;
        const expectedBold =
          !isApaCap && blk.role === "h4" && rule.headings.indentSubheadings ? false : true;
        const badAlign = jcEff !== "left";
        const badSize =
          firstRunEff !== null && Math.abs(firstRunEff.sizePt - targetPt) > 0.5;
        const badBold = isBold !== expectedBold;
        const actualLeftTwip = Number(getWAttr(hIndEl, "left") ?? 0);
        const actualHangingTwip = Number(getWAttr(hIndEl, "hanging") ?? 0);
        const hasOutlineNum =
          getActiveNumPrInfo(pPr) !== null ||
          Boolean(
            resolveStyleProp(styleCtx, `Heading${hNum}`, "hasNumPr") ||
              resolveStyleProp(styleCtx, blk.pStyleVal, "hasNumPr")
          );
        const visualLeftTwip =
          hasOutlineNum && actualHangingTwip > 0
            ? Math.max(0, actualLeftTwip - actualHangingTwip)
            : actualLeftTwip;
        const expectedLeftTwip =
          !isH3Italic && !isApaCap && blk.role === "h3" && rule.headings.indentSubheadings
            ? 340
            : !isApaCap && blk.role === "h4" && rule.headings.indentSubheadings
            ? 680
            : 0;
        const delegatesIndentToNumbering = hasOutlineNum;
        const badIndent =
          !delegatesIndentToNumbering &&
          Math.abs(visualLeftTwip - expectedLeftTwip) > 85;
        if (badAlign || badSize || badBold || badIndent || hasForbiddenFirstLine) {
          hasHeadingProblem = true;
        }
      }

      if (!isStrictTemplateMode && hasHeadingProblem) {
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
        if (!isStrictTemplateMode && hasConflictingDirectSz) {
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
        const rawLeft = getWAttr(indEl, "left");
        const actualLeftTwip =
          rawLeft !== null && Number.isFinite(Number(rawLeft))
            ? Number(rawLeft)
            : resolveStyleProp(styleCtx, blk.pStyleVal, "leftIndTwip") ?? 0;
        if (
          hasRawTab ||
          Math.abs(actualFirstLine - targetIndentTwip) > 160 ||
          Math.abs(actualLeftTwip - auditCurrentSectionLeftIndent) > 85
        ) {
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
    (isStrictTemplateMode ? rule.lineSpacing : styleCtx.defaultLineSpacing);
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
      autoFixable: auditAutoCorrect,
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
    headingJumps +
    directOverrideHeadings +
    (isStrictTemplateMode ? 0 : excessEmptyParagraphs);

  if (consistencyProblemCount === 0) {
    passedChecks++;
  } else {
    if (!isStrictTemplateMode && excessEmptyParagraphs > 0) {
      issues.push({
        id: "excess-empty-paragraphs",
        category: "consistency",
        severity: "warning",
        title: `${excessEmptyParagraphs} paragraf kosong berulang terdeteksi`,
        detail:
          "Terdapat baris Enter kosong berulang sebagai pemisah manual. Auto-Fix membersihkannya dengan aman.",
        autoFixable: auditAutoCorrect,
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
        autoFixable: auditAutoCorrect,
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

  const hasCoverPage = blocks.some(
    (b) => b.role === "cover" || b.role === "cover-table"
  );
  const tocParagraphCount = blocks.filter(
    (b) => b.role === "toc" || b.role === "toc-entry"
  ).length;
  const tocTableRowCount = blocks.reduce((acc, b, idx) => {
    if (
      (b.role === "table" || b.role === "layout-table") &&
      isLikelyTocTable(b.el, blocks[idx - 1]?.role)
    ) {
      return acc + findDirectChildren(b.el, "tr").length;
    }
    return acc;
  }, 0);
  const tocCount = tocParagraphCount + tocTableRowCount;
  const hasTableOfContents =
    tocCount > 0 || blocks.some((b) => b.role === "toc-heading");

  // Hasil Cek 10 (kondisional): Deteksi kata/kalimat asing yang belum tercetak miring pada laporan Indonesia
  let totalAuditChecks = totalChecks;
  if (shouldCheckForeignTerms(rule, blocks, options?.aiAnalysis, options?.mode)) {
    totalAuditChecks++;
    const auditDominantLang = detectDominantBodyLanguage(blocks, options?.aiAnalysis);
    let unitalicizedForeignCount = 0;
    const foreignExamples: string[] = [];
    const seenExamples = new Set<string>();
    for (const blk of collectForeignEligibleBlocks(blocks)) {
      const { fullText, chunks } = extractParagraphRunTextMap(
        blk.el,
        blk.pStyleVal,
        styleCtx
      );
      const pIdx = auditDirectParaIndexMap.get(blk.el);
      const finder = buildHybridForeignFinder(
        options?.aiAnalysis,
        pIdx !== undefined ? [pIdx] : [],
        auditDominantLang,
        blk.role === "caption" || blk.role === "caption-cont"
      );
      const spans = finder(fullText);
      const missing = findUnitalicizedSpansInParagraph(chunks, spans);
      for (const m of missing) {
        unitalicizedForeignCount++;
        const label = (m.term ?? "").trim();
        const key = label.toLowerCase();
        if (label && !seenExamples.has(key) && foreignExamples.length < 5) {
          seenExamples.add(key);
          foreignExamples.push(label.slice(0, 48));
        }
      }
    }
    if (unitalicizedForeignCount === 0) {
      passedChecks++;
    } else {
      issues.push({
        id: "foreign-italic",
        category: "language",
        severity: "warning",
        title: `${unitalicizedForeignCount} kata/kalimat asing belum dimiringkan`,
        detail:
          "Kata, frasa, atau kalimat bahasa asing pada laporan berbahasa Indonesia wajib tercetak miring (italic) sesuai EYD.",
        autoFixable: true,
        examples: foreignExamples,
      });
    }
  }

  const score = Math.round((passedChecks / totalAuditChecks) * 100);

  return {
    fileName: file.name,
    score,
    totalChecks: totalAuditChecks,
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
      hasCoverPage,
      hasTableOfContents,
      tocCount,
      hasPageNumbers: pageNumberAudit.hasPageNumbers,
      pageNumberSummary: pageNumberAudit.summary,
      styleConsistency: {
        headingJumps,
        directOverrideHeadings,
        excessEmptyParagraphs,
      },
    },
  };
}

function normalizeHeaderFooterXml(
  xmlDoc: Document,
  font: string,
  sizeHalfPt?: number,
  markBeginFieldsDirty = false
): void {
  const ps = xmlDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    const p = ps[i];
    if (markBeginFieldsDirty) {
      const flds = p.getElementsByTagNameNS(W_NS, "fldChar");
      for (let fIdx = 0; fIdx < flds.length; fIdx++) {
        if (getWAttr(flds[fIdx], "fldCharType") === "begin") {
          setWAttr(flds[fIdx], "dirty", "true");
        }
      }
    }
    const pPr = findDirectChild(p, "pPr");
    const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
    if (pPrRPr) {
      const rFonts = getOrCreateOrderedChild(xmlDoc, pPrRPr, "rFonts", RPR_SEQUENCE);
      clearThemeFontAttrs(rFonts);
      setWAttr(rFonts, "ascii", font);
      setWAttr(rFonts, "hAnsi", font);
      setWAttr(rFonts, "cs", font);
      setWAttr(rFonts, "eastAsia", font);
      if (sizeHalfPt !== undefined) {
        const sz = getOrCreateOrderedChild(xmlDoc, pPrRPr, "sz", RPR_SEQUENCE);
        setWAttr(sz, "val", String(sizeHalfPt));
        const szCs = getOrCreateOrderedChild(xmlDoc, pPrRPr, "szCs", RPR_SEQUENCE);
        setWAttr(szCs, "val", String(sizeHalfPt));
      }
      sortChildrenBySequence(pPrRPr, RPR_SEQUENCE);
    }
    applyRunFormatting(xmlDoc, p, { font, sizeHalfPt });
  }
  preserveAllWhitespaceInDoc(xmlDoc);
}

function normalizeFootnotesXml(fnDoc: Document, font: string): void {
  const footnotes = fnDoc.getElementsByTagNameNS(W_NS, "footnote");
  const normalizeRPrFont = (rPr: Element | null) => {
    if (!rPr) return;
    const rFonts = getOrCreateOrderedChild(fnDoc, rPr, "rFonts", RPR_SEQUENCE);
    clearThemeFontAttrs(rFonts);
    setWAttr(rFonts, "ascii", font);
    setWAttr(rFonts, "hAnsi", font);
    setWAttr(rFonts, "cs", font);
    setWAttr(rFonts, "eastAsia", font);
    sortChildrenBySequence(rPr, RPR_SEQUENCE);
  };

  for (let i = 0; i < footnotes.length; i++) {
    const fn = footnotes[i];
    const fnId = Number(getWAttr(fn, "id") ?? "");
    const fnType = getWAttr(fn, "type") ?? "";
    if (
      fnType === "separator" ||
      fnType === "continuationSeparator" ||
      Number.isNaN(fnId) ||
      fnId <= 0
    ) {
      continue;
    }
    const ps = fn.getElementsByTagNameNS(W_NS, "p");
    for (let j = 0; j < ps.length; j++) {
      const p = ps[j];
      const pPr = findDirectChild(p, "pPr");
      const pPrRPr = pPr ? findDirectChild(pPr, "rPr") : null;
      normalizeRPrFont(pPrRPr);
      for (const r of getParagraphVisibleRuns(p)) {
        const rPr = getOrCreateFirstChild(fnDoc, r, "rPr");
        normalizeRPrFont(rPr);
      }
    }
  }
  preserveAllWhitespaceInDoc(fnDoc);
}

function splitTrailingSubheadingFromBody(
  doc: Document,
  body: Element,
  el: Element,
  origParaIndicesMap?: WeakMap<Element, number[]>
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
  if (origParaIndicesMap) {
    const parentIndices = origParaIndicesMap.get(el);
    if (parentIndices) origParaIndicesMap.set(newP, [...parentIndices]);
  }
  return true;
}

function splitGluedTrailingFromCaption(
  doc: Document,
  body: Element,
  el: Element,
  origParaIndicesMap?: WeakMap<Element, number[]>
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
  if (origParaIndicesMap) {
    const parentIndices = origParaIndicesMap.get(el);
    if (parentIndices) origParaIndicesMap.set(newP, [...parentIndices]);
  }
  return true;
}

function healPdfLayoutArtifacts(
  doc: Document,
  body: Element,
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  bulletNumKeys: Set<string> = new Set(),
  numberingDoc?: Document | null,
  origParaIndicesMap?: WeakMap<Element, number[]>
): void {
  const initialBlocks = getClassifiedBlocks(
    body,
    rule,
    styleCtx,
    bulletNumKeys,
    numberingDoc
  );

  // 1. Pisahkan sub-bab bold yang menempel di ujung paragraf isi, serta paragraf/label yang sempat menempel di ujung caption
  for (const blk of initialBlocks) {
    if (blk.role === "body" && blk.el.localName === "p") {
      splitTrailingSubheadingFromBody(doc, body, blk.el, origParaIndicesMap);
    } else if (blk.role === "caption" && blk.el.localName === "p") {
      splitGluedTrailingFromCaption(doc, body, blk.el, origParaIndicesMap);
    }
  }

  // 2. Hapus artefak nomor halaman PDF yang tertanam di body (1, 23, 24, 2735, 2836, dst.)
  let blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  for (const blk of blocks) {
    if (blk.role === "pdf-page-artifact" && blk.el.parentNode === body) {
      body.removeChild(blk.el);
    }
  }

  // 3. Gabungkan caption multi-baris ("Gambar 5... CV" + "Garuda Sriwijaya Cutting") dan kalimat body terpotong PDF wrap
  blocks = getClassifiedBlocks(body, rule, styleCtx, bulletNumKeys, numberingDoc);
  const toRemove: Element[] = [];
  let activeMergeTarget: ClassifiedBlock | null = null;

  for (let i = 0; i < blocks.length; i++) {
    const cur = blocks[i];
    if (cur.role === "caption-cont" && activeMergeTarget?.role === "caption") {
      mergeParagraphInto(activeMergeTarget.el, cur.el, doc);
      if (origParaIndicesMap) {
        origParaIndicesMap.set(activeMergeTarget.el, [
          ...(origParaIndicesMap.get(activeMergeTarget.el) ?? []),
          ...(origParaIndicesMap.get(cur.el) ?? []),
        ]);
      }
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
          if (origParaIndicesMap) {
            origParaIndicesMap.set(targetP, [
              ...(origParaIndicesMap.get(targetP) ?? []),
              ...(origParaIndicesMap.get(cur.el) ?? []),
            ]);
          }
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
  rule: FormatRule,
  options?: {
    autoCorrectStructure?: boolean;
    aiAnalysis?: AiDocumentAnalysis;
    mode?: ProcessingMode;
    onStats?: (stats: AutoFixStats) => void;
  }
): Promise<Blob> {
  const isStrictTemplateMode = rule.autoCorrectStructure === false;
  const effectiveMode: ProcessingMode | "legacy" =
    options?.mode ?? (options?.aiAnalysis?.source === "ai" ? "ai" : "legacy");
  const autoCorrect =
    options?.autoCorrectStructure !== false &&
    (effectiveMode === "ai" || !isStrictTemplateMode);
  const isStandardMode = effectiveMode === "standard";
  const isAiMode = effectiveMode === "ai";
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
  const themeFile = zip.file("word/theme/theme1.xml");
  const themeDoc = themeFile
    ? parser.parseFromString(await themeFile.async("text"), "application/xml")
    : null;
  const styleCtx = parseStylesContext(stylesDoc, themeDoc);
  const numberingFile = zip.file("word/numbering.xml");
  const numberingDoc = numberingFile
    ? parser.parseFromString(await numberingFile.async("text"), "application/xml")
    : null;
  const bulletNumKeys = parseBulletNumKeys(numberingDoc);
  const numberingMap = parseNumberingMap(numberingDoc);

  const isTwoColumn = rule.columns === 2;
  const pnCfgForDoc = resolvePageNumberingMode(rule);
  const shouldConvertArabicBabToRoman =
    autoCorrect &&
    (pnCfgForDoc.mode === "kampus" ||
      Boolean(pnCfgForDoc.frontMatterRoman) ||
      rule.badge === "Kampus");
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) throw new Error("Struktur <w:body> tidak ditemukan.");

  const origParaIndicesMap = new WeakMap<Element, number[]>();
  findDirectChildren(body, "p").forEach((pEl, idx) => {
    origParaIndicesMap.set(pEl, [idx]);
  });

  // 1. Pulihkan struktur yang terbelah akibat konversi PDF / proses lama (hanya mode Auto-Correct ON & non-Standar)
  if (autoCorrect && !isStandardMode) {
    healPdfLayoutArtifacts(
      doc,
      body,
      rule,
      styleCtx,
      bulletNumKeys,
      numberingDoc,
      origParaIndicesMap
    );
  }

  // 2. Konfigurasi multi-section (<w:sectPr>), nomor halaman otomatis (PAGE), kertas, margin & kolom
  const { blocks, sectionMaxWidthEmu, sectionPrintableTwip } =
    await setupSectionsAndPageNumbering(
      doc,
      body,
      zip,
      parser,
      serializer,
      rule,
      styleCtx,
      bulletNumKeys,
      numberingDoc,
      autoCorrect,
      effectiveMode,
      options?.aiAnalysis,
      origParaIndicesMap
    );

  const aiSpecialRoleMap = new WeakMap<Element, AiBlueprintRole>();
  const aiDecisionByEl = new WeakMap<Element, AiParagraphItalicDecision>();
  const promotedTypoWarningsByEl = new Map<
    Element,
    Array<{ warningIdx: number; patch: AiTextPatch }>
  >();
  const appliedPromotedWarningIndices = new Set<number>();
  const appliedPatchesList: Array<AiTextPatch & { index: number }> = [];
  let aiHeadingStructureCount = 0;
  let aiPageBreakCount = 0;
  let aiNumberingFixCount = 0;
  let aiTypoFixedCount = 0;
  let aiForeignItalicCount = 0;

  if (autoCorrect && isAiMode && options?.aiAnalysis?.source === "ai") {
    aiHeadingStructureCount = applyAiBlueprintDirectives(
      blocks,
      origParaIndicesMap,
      options.aiAnalysis,
      aiSpecialRoleMap,
      aiDecisionByEl
    );
    verifyAndConstrainAiBlueprint(
      blocks,
      origParaIndicesMap,
      options.aiAnalysis,
      rule,
      aiSpecialRoleMap,
      aiDecisionByEl
    );

    const rawWarnings = options.aiAnalysis.editorialWarnings ?? [];
    if (rawWarnings.length > 0) {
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
        const promotedPatch = extractSafeTypoPatchFromWarning(
          w,
          getParagraphText(targetBlk.el)
        );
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
    }
  }

  // Lindungi heading utama (DAFTAR PUSTAKA, REFERENSI, LAMPIRAN, dll.) agar tidak pernah mendapat indentasi gantung bibliography
  for (const blk of blocks) {
    if (blk.el.localName !== "p" || blk.role !== "bibliography") continue;
    if (isProtectedTopHeadingText(blk.text)) {
      blk.role = "h1";
    }
  }

  const fallbackWidthEmu = getTableTargetWidthTwip(rule) * 635;

  const font = rule.fontFamily;
  const bodyHalfPt = Math.round(rule.fontSizePt * 2);
  const h1HalfPt = Math.round(rule.headings.h1Pt * 2);
  const h2HalfPt = Math.round(rule.headings.h2Pt * 2);
  const h3HalfPt = Math.round(rule.headings.h3Pt * 2);
  const h4HalfPt = Math.round((rule.headings.h4Pt ?? rule.headings.h3Pt) * 2);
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
  const isH3Italic = hasH3Italic(rule);
  const isApaCap = hasApaCaption(rule);
  const isAbstractNoIndent = hasAbstractNoIndent(rule);
  const pnHalfPt = Math.round(rule.fontSizePt * 2);

  let prevWasBabOnly = false;
  let fixPrevWasHeading = false;
  let currentSectionLeftIndent = 0;
  const emptyToRemove: Element[] = [];
  const removedSet = new Set<Element>();
  let strictProtectedListZone = false;
  let inCompactFrontMatterSheet = false;

  for (let bIdx = 0; bIdx < blocks.length; bIdx++) {
    const blk = blocks[bIdx];
    const el = blk.el;

    if (!autoCorrect) {
      if (blk.role === "h1" || blk.role === "toc-heading") {
        strictProtectedListZone =
          /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)|DAFTAR\s+(?:ISI|TABEL|GAMBAR|LAMPIRAN)|TABLE\s+OF\s+CONTENTS)\b/i.test(
            blk.text
          );
      }
      const isHeading =
        blk.role === "h1" ||
        blk.role === "h2" ||
        blk.role === "h3" ||
        blk.role === "h4" ||
        blk.role === "h5" ||
        blk.role === "toc-heading";
      if (blk.role === "table" && isStrictDataTable(el)) {
        const tableFontHalfPt = Math.round(
          (rule.table?.fontSizePt ?? Math.min(rule.fontSizePt, 11)) * 2
        );
        for (const cell of findDirectChildren(el, "tr").flatMap((row) =>
          findDirectChildren(row, "tc")
        )) {
          for (const paragraph of findDirectChildren(cell, "p")) {
            applyRunFormatting(doc, paragraph, {
              font,
              sizeHalfPt: tableFontHalfPt,
              color: "000000",
            });
          }
        }
        fixPrevWasHeading = false;
      } else if (blk.role === "body" && el.localName === "p") {
        const pPr = getOrCreateFirstChild(doc, el, "pPr");
        const txt = getParagraphText(el);
        const bodySpec = getBodyParagraphLayoutSpec(
          txt,
          blk.hasSoftBreak,
          fixPrevWasHeading,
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
        });
        fixPrevWasHeading = false;
      } else if (isHeading) {
        if (el.localName === "p" && blk.role !== "toc-heading") {
          const headingSize =
            blk.role === "h1"
              ? h1HalfPt
              : blk.role === "h2"
                ? h2HalfPt
                  : blk.role === "h3"
                  ? h3HalfPt
                    : blk.role === "h4"
                      ? h4HalfPt
                  : undefined;
          applyRunFormatting(doc, el, {
            font,
            ...(headingSize !== undefined ? { sizeHalfPt: headingSize } : {}),
            color: "000000",
          });
        }
        const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
        if (blk.role === "h1" || blk.role === "toc-heading") {
          currentSectionLeftIndent = 0;
        } else if (blk.role === "h2") {
          currentSectionLeftIndent = headingIndent.visualLeftTwip;
        } else if (blk.role === "h3" || blk.role === "h4" || blk.role === "h5") {
          currentSectionLeftIndent = rule.headings.indentBodyUnderSubheadings
            ? headingIndent.leftTwip
            : headingIndent.visualLeftTwip;
        }
        fixPrevWasHeading = blk.role !== "toc-heading";
      } else if (
        (blk.role === "list" && !strictProtectedListZone) ||
        blk.role === "caption" ||
        blk.role === "caption-cont"
      ) {
        if (el.localName === "p") {
          applyRunFormatting(doc, el, {
            font,
            sizeHalfPt: blk.role === "list" ? bodyHalfPt : captionHalfPt,
            color: "000000",
          });
        }
        fixPrevWasHeading = false;
      } else if (blk.role !== "empty" && blk.role !== "protected-empty") {
        fixPrevWasHeading = false;
      } else {
        // Empty paragraphs do not break the "first paragraph after heading" relationship.
      }
      continue;
    }

    if (blk.role === "cover-table" || blk.role === "layout-table") {
      if (blk.role === "layout-table" && shouldConvertArabicBabToRoman) {
        if (normalizeArabicBabToRomanInTable(el, styleCtx) && isAiMode) {
          aiNumberingFixCount++;
        }
      }
      if (autoCorrect) {
        let prevNonEmptyRole: BlockRole | undefined;
        for (let k = bIdx - 1; k >= 0; k--) {
          const r = blocks[k].role;
          if (r !== "empty" && r !== "protected-empty" && r !== "hidden-anchor") {
            prevNonEmptyRole = r;
            break;
          }
        }
        const isTocTbl =
          blk.role === "layout-table" && isLikelyTocTable(el, prevNonEmptyRole);
        normalizeCoverTable(doc, el, rule, blk.role === "layout-table", isTocTbl);
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "table") {
      if (shouldConvertArabicBabToRoman) {
        if (normalizeArabicBabToRomanInTable(el, styleCtx) && isAiMode) {
          aiNumberingFixCount++;
        }
      }
      if (autoCorrect) {
        let prevNonEmptyRole: BlockRole | undefined;
        for (let k = bIdx - 1; k >= 0; k--) {
          const r = blocks[k].role;
          if (r !== "empty" && r !== "protected-empty" && r !== "hidden-anchor") {
            prevNonEmptyRole = r;
            break;
          }
        }
        const isTocTbl = isLikelyTocTable(el, prevNonEmptyRole);
        normalizeTable(doc, el, rule, sectionPrintableTwip[blk.sectionIndex], isTocTbl);
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (el.localName !== "p") continue;
    if (aiSpecialRoleMap.get(el) === "skip") {
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    const aiDec = isAiMode ? aiDecisionByEl.get(el) : undefined;
    const specialRole = isAiMode ? aiSpecialRoleMap.get(el) : undefined;
    const aiRequestedAlign =
      aiDec?.alignment && aiDec.alignment !== "keep"
        ? aiDec.alignment === "justify"
          ? "both"
          : aiDec.alignment
        : undefined;

    if (blk.role === "hidden-anchor" || blk.role === "protected-empty") {
      if (blk.role === "protected-empty" && hasParagraphMath(el)) {
        fixPrevWasHeading = false;
      }
      prevWasBabOnly = false;
      continue;
    }

    if (blk.role === "empty" || blk.role === "pdf-page-artifact") {
      if (blk.role === "empty") {
        let alreadyKeptBlankInGap = false;
        let prevIsCode = false;
        for (let k = bIdx - 1; k >= 0; k--) {
          const prevBlk = blocks[k];
          if (prevBlk.role === "empty") {
            if (!removedSet.has(prevBlk.el)) {
              alreadyKeptBlankInGap = true;
            }
            continue;
          }
          if (
            prevBlk.role === "code" ||
            (prevBlk.el.localName === "p" &&
              getParagraphDominantMonospaceFont(
                prevBlk.el,
                findDirectChild(prevBlk.el, "pPr"),
                prevBlk.pStyleVal,
                styleCtx
              ) !== null)
          ) {
            prevIsCode = true;
          }
          break;
        }
        let nextIsCode = false;
        if (prevIsCode && !alreadyKeptBlankInGap) {
          for (let m = bIdx + 1; m < blocks.length; m++) {
            const nextBlk = blocks[m];
            if (nextBlk.role === "empty") continue;
            if (
              nextBlk.role === "code" ||
              (nextBlk.el.localName === "p" &&
                getParagraphDominantMonospaceFont(
                  nextBlk.el,
                  findDirectChild(nextBlk.el, "pPr"),
                  nextBlk.pStyleVal,
                  styleCtx
                ) !== null)
            ) {
              nextIsCode = true;
            }
            break;
          }
        }
        if (prevIsCode && nextIsCode && !alreadyKeptBlankInGap) {
          if (autoCorrect) {
            const sepPPr = getOrCreateFirstChild(doc, el, "pPr");
            setSpacing(doc, sepPPr, 240, 0, 40);
          }
          continue;
        }
      }
      if (autoCorrect && !isStandardMode && !hasParagraphMath(el)) {
        emptyToRemove.push(el);
        removedSet.add(el);
      }
      continue;
    }

    const pPr = getOrCreateFirstChild(doc, el, "pPr");
    const maxImgEmu = sectionMaxWidthEmu[blk.sectionIndex] ?? fallbackWidthEmu;
    if (autoCorrect && hasParagraphDrawing(el)) {
      fitInlineImagesToWidth(el, maxImgEmu);
    }

    if (blk.role === "equation") {
      clearHeadingStyle(pPr);
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "media") {
      if (autoCorrect) {
        clearHeadingStyle(pPr);
        setAlignment(doc, pPr, isApaCap ? "left" : "center");
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
        setSpacing(doc, pPr, isApaCap ? lineTwip : 240, isApaCap ? 0 : 80, isApaCap ? 0 : 80);
        if (isAiMode) {
          const nextSpecial = blocks[bIdx + 1]
            ? aiSpecialRoleMap.get(blocks[bIdx + 1].el)
            : undefined;
          if (
            nextSpecial === "caption_figure" ||
            blocks[bIdx + 1]?.role === "caption"
          ) {
            getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
          }
        }
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    // Blok Kode / SQL: jaga font monospace asli, spasi indentasi awal, rata kiri, spasi tunggal 1.0, tanpa justify/firstLine/EYD
    if (blk.role === "code") {
      if (autoCorrect) {
        clearHeadingStyle(pPr);
        removeDirectChildren(pPr, "outlineLvl");
        removeDirectChildren(pPr, "pageBreakBefore");
        removeDirectChildren(pPr, "keepNext");
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        const existingInd = findDirectChild(pPr, "ind");
        const existingLeftAttr = existingInd ? getWAttr(existingInd, "left") : null;
        const parsedLeft = existingLeftAttr !== null ? Number(existingLeftAttr) : NaN;
        const preservedCodeLeft =
          Number.isFinite(parsedLeft) && parsedLeft >= 0
            ? Math.max(currentSectionLeftIndent, parsedLeft)
            : currentSectionLeftIndent;
        setIndent(doc, pPr, { left: preservedCodeLeft, firstLine: 0 });
        setSpacing(doc, pPr, 240, 0, 40);
        const origMonoFont = getParagraphDominantMonospaceFont(
          el,
          pPr,
          blk.pStyleVal,
          styleCtx
        );
        const origCodeSz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
        applyRunFormatting(doc, el, {
          font: origMonoFont ?? "Consolas",
          sizeHalfPt: origCodeSz && origCodeSz <= 24 ? origCodeSz : 19,
          color: "000000",
          bold: false,
          italic: false,
          caps: false,
        });
      }
      prevWasBabOnly = false;
      fixPrevWasHeading = false;
      continue;
    }

    if (blk.role === "body" || blk.role === "bibliography") {
      stripLeadingIndentTab(el);
    }

    const rawTxtBeforeTrim = getParagraphText(el);
    const preTrimLeftTwip = Number(
      getWAttr(findDirectChild(pPr, "ind"), "left") ?? 0
    );
    const origCoverSp = findDirectChild(pPr, "spacing");
    const origCoverBeforeAttr = origCoverSp ? getWAttr(origCoverSp, "before") : null;
    const origCoverAfterAttr = origCoverSp ? getWAttr(origCoverSp, "after") : null;
    const origCoverLine = origCoverSp ? Number(getWAttr(origCoverSp, "line") ?? 0) : 0;
    const origParaBold = isParagraphBold(
      el,
      resolveStyleProp(styleCtx, blk.pStyleVal, "bold") ?? false
    );

    if (autoCorrect && !isStandardMode) {
      if (isAiMode && aiDec?.numberingFix) {
        if (applyMechanicalTextDiffToRuns(el, aiDec.numberingFix)) {
          aiNumberingFixCount++;
        }
      }
      if (
        isAiMode &&
        (blk.role === "body" ||
          blk.role === "list" ||
          blk.role === "abstract-body" ||
          blk.role === "h1" ||
          blk.role === "h2" ||
          blk.role === "h3" ||
          blk.role === "h4" ||
          blk.role === "caption")
      ) {
        const appliedKeysOnPara = new Set<string>();
        if (aiDec?.textPatches && aiDec.textPatches.length > 0) {
          for (const patch of aiDec.textPatches) {
            if (applyTextPatchesToRuns(el, [patch]) > 0) {
              aiTypoFixedCount++;
              appliedPatchesList.push({ ...patch, index: blk.index });
              appliedKeysOnPara.add(`${patch.find}\u0000${patch.replace}`);
            }
          }
        }
        const promotedForEl = promotedTypoWarningsByEl.get(el);
        if (promotedForEl && promotedForEl.length > 0) {
          for (const item of promotedForEl) {
            const k = `${item.patch.find}\u0000${item.patch.replace}`;
            if (appliedKeysOnPara.has(k)) {
              appliedPromotedWarningIndices.add(item.warningIdx);
              continue;
            }
            if (applyTextPatchesToRuns(el, [item.patch]) > 0) {
              aiTypoFixedCount++;
              appliedPatchesList.push({ ...item.patch, index: blk.index });
              appliedKeysOnPara.add(k);
              appliedPromotedWarningIndices.add(item.warningIdx);
            }
          }
        }
      }
      cleanSpacesInParagraph(el);
      if (
        isAiMode &&
        (blk.role === "body" ||
          blk.role === "list" ||
          blk.role === "abstract-body")
      ) {
        if (cleanStrayBodyPunctuationInRuns(el)) {
          aiTypoFixedCount++;
        }
      }
    }

    if (shouldConvertArabicBabToRoman) {
      const isBabConvertibleRole =
        blk.role !== "cover" &&
        blk.role !== "signature" &&
        blk.role !== "bibliography" &&
        blk.role !== "paper-header" &&
        blk.role !== "title-repeat" &&
        specialRole !== "code" &&
        specialRole !== "cover" &&
        specialRole !== "bibliography" &&
        getParagraphDominantMonospaceFont(
          el,
          findDirectChild(el, "pPr"),
          blk.pStyleVal,
          styleCtx
        ) === null;
      if (isBabConvertibleRole) {
        const allowLinkInPara =
          blk.role === "toc" ||
          blk.role === "toc-entry" ||
          blk.role === "toc-heading" ||
          blk.role === "h1";
        if (
          normalizeArabicBabToRomanInRuns(el, {
            allowHyperlink: allowLinkInPara,
            styleCtx,
          }) &&
          isAiMode
        ) {
          aiNumberingFixCount++;
        }
      }
    }
    const txt = getParagraphText(el);

    // A. Halaman Cover (pertahankan w:spacing vertikal & w:b asli pada nama/NIM/institusi)
    if (blk.role === "cover") {
      if (!autoCorrect) {
        continue;
      }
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

      // Pertahankan spasi ringkas lembar cover/judul agar tidak meluber ke halaman kedua (kecuali APA 7th Title Page yang mewajibkan 2.0)
      const isApaCover = isApaCap || rule.id === "apa-standar";
      const targetCoverLine = isApaCover
        ? lineTwip
        : origCoverLine > 0
          ? Math.min(origCoverLine, lineTwip)
          : Math.min(276, lineTwip);

      if (origCoverBeforeAttr !== null || origCoverAfterAttr !== null) {
        const spEl = getOrCreateOrderedChild(doc, pPr, "spacing", PPR_SEQUENCE);
        if (origCoverLine > 0 || isApaCover) {
          setWAttr(spEl, "line", String(targetCoverLine));
          setWAttr(spEl, "lineRule", "auto");
        }
        if (origCoverBeforeAttr !== null) {
          setWAttr(spEl, "before", origCoverBeforeAttr);
        }
        if (origCoverAfterAttr !== null) {
          setWAttr(spEl, "after", origCoverAfterAttr);
        }
      } else {
        const spEl = getOrCreateOrderedChild(doc, pPr, "spacing", PPR_SEQUENCE);
        setWAttr(spEl, "line", String(targetCoverLine));
        setWAttr(spEl, "lineRule", "auto");
        if (isApaCap) {
          setWAttr(spEl, "before", "0");
          setWAttr(spEl, "after", "0");
        }
      }

      const hasColon = txt.includes(":");
      const isSubtitle = /^(disusun untuk|diajukan sebagai|diajukan untuk)/i.test(txt);
      const isCoverHeading =
        !hasColon && txt === txt.toUpperCase() && /[A-Z]{3,}/.test(txt);
      const isYearLine = /^(?:19|20)\d{2}(?:\s*\/\s*(?:19|20)\d{2})?$/.test(txt);
      const preserveBoldVal: boolean | undefined =
        isCoverHeading || isYearLine || origParaBold ? true : undefined;
      const origCoverRunSz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
      const targetCoverHalfPt =
        isCoverHeading && !isApaCap && rule.headings.h1Pt > rule.fontSizePt
          ? Math.max(h1HalfPt, 26)
          : !isCoverHeading && !isApaCover && origCoverRunSz && origCoverRunSz < bodyHalfPt
            ? origCoverRunSz
            : bodyHalfPt;

      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: targetCoverHalfPt,
        color: "000000",
        bold: preserveBoldVal,
        italic: isSubtitle ? true : undefined,
        caps: false,
      });
      continue;
    }

    // B. Header Artikel / Paper / MLA (tanpa cover terpisah)
    if (blk.role === "paper-header") {
      if (!autoCorrect) continue;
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
      if (!autoCorrect) continue;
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
    if (blk.role === "toc" || blk.role === "toc-entry") {
      if (!autoCorrect) continue;
      const tocLeftTwip = computeTocLeftTwip(rawTxtBeforeTrim, preTrimLeftTwip);
      const tocRightTabTwip =
        sectionPrintableTwip[blk.sectionIndex] ?? getContentWidthTwip(rule);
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
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        setIndent(doc, pPr, {
          left: tocLeftTwip,
          firstLine: 0,
        });
        setSpacing(
          doc,
          pPr,
          Math.min(lineTwip, 300),
          tocLeftTwip === 0 ? (rule.spaceAfterPt === 0 ? 0 : 60) : 0,
          rule.spaceAfterPt === 0 ? 0 : 40
        );
      } else {
        setIndent(doc, pPr, {
          left: tocLeftTwip,
          firstLine: 0,
        });
      }
      const tocHasTabChar = hasParagraphTab(el) || /\t/.test(rawTxtBeforeTrim);
      syncTocRightTabStops(doc, pPr, tocRightTabTwip, tocHasTabChar);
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
      if (!autoCorrect) continue;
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
      if (!autoCorrect) {
        applyRunFormatting(doc, el, { font, sizeHalfPt: bodyHalfPt });
        continue;
      }
      if (isAbstractNoIndent) {
        const isKeywordsLine = /^Keywords\s*:/i.test(txt);
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        setSpacing(doc, pPr, lineTwip, 0, 0);
        if (isKeywordsLine) {
          removeDirectChildren(pPr, "tabs");
          stripLeadingIndentTab(el);
          setIndent(doc, pPr, { left: 0, firstLine: firstLineTwip });
          applyRunFormatting(doc, el, {
            font,
            sizeHalfPt: bodyHalfPt,
            color: "000000",
            bold: false,
            caps: false,
          });
          applyPrefixItalicFormatting(doc, el, /^Keywords\s*:/i);
        } else {
          setIndent(doc, pPr, { left: 0, firstLine: 0 });
          applyRunFormatting(doc, el, {
            font,
            sizeHalfPt: bodyHalfPt,
            color: "000000",
            caps: false,
          });
        }
      } else {
        setAlignment(doc, pPr, bodyAlign);
        applyRunFormatting(doc, el, {
          font,
          color: "000000",
        });
      }
      continue;
    }

    // F. Heading 1 & TOC Heading
    if (blk.role === "h1" || blk.role === "toc-heading") {
      currentSectionLeftIndent = 0;
      if (!autoCorrect) {
        const hasRealH1 =
          blk.role !== "toc-heading" &&
          (/^(?:heading|judul)/i.test(blk.pStyleVal) ||
            getWAttr(findDirectChild(pPr, "outlineLvl"), "val") === "0");
        if (hasRealH1) {
          applyRunFormatting(doc, el, { font });
        }
        prevWasBabOnly = BAB_ONLY_RE.test(txt);
        fixPrevWasHeading = blk.role !== "toc-heading";
        continue;
      }

      inCompactFrontMatterSheet =
        /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN|JUDUL)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN.*)?)\b/i.test(
          txt.trim()
        );
      const keepExistingManualBreak =
        isAiMode || rule.id.startsWith("custom-template-");
      const hasAlreadyBreak = hasPrecedingManualOrSectionBreak(
        blocks,
        bIdx,
        removedSet,
        keepExistingManualBreak
      );
      const afterSectionBreak = isImmediatelyAfterSectionBreak(
        blocks,
        bIdx,
        removedSet
      );
      const isFrontMatterTitle =
        specialRole === "front_matter_title" ||
        blk.role === "toc-heading" ||
        (FRONT_MATTER_HEADING_RE.test(txt.trim()) &&
          !BIB_HEADING_RE.test(txt.trim()) &&
          !/^LAMPIRAN\b/i.test(txt.trim()));
      const h1StyleHasNumPr =
        !isFrontMatterTitle &&
        Boolean(
          resolveStyleProp(styleCtx, "Heading1", "hasNumPr") ||
            resolveStyleProp(styleCtx, blk.pStyleVal, "hasNumPr")
        );
      const h1HasNumPr =
        !isFrontMatterTitle &&
        (getActiveNumPrInfo(pPr) !== null || h1StyleHasNumPr);

      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", "Heading1");
      if (!isStandardMode) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      if (isAiMode) {
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
      }

      const isBibHeading = BIB_HEADING_RE.test(txt);
      const wantsPageBreak = isStandardMode
        ? false
        : isAiMode && aiDec?.pageBreakBefore !== undefined
          ? aiDec.pageBreakBefore
          : isFrontMatterTitle
            ? Boolean(rule.pageNumbering?.frontMatterRoman || rule.headings.h1PageBreak)
            : isBibHeading
              ? Boolean(rule.bibliography?.pageBreakBefore)
              : Boolean(rule.headings.h1PageBreak);

      const usePageBreak =
        wantsPageBreak &&
        !prevWasBabOnly &&
        !hasAlreadyBreak &&
        blk.index > 0;

      if (usePageBreak) {
        // Cegah halaman kosong ganda jika blok sebelumnya sudah mengakhiri dengan manual page break
        for (let k = bIdx - 1; k >= 0; k--) {
          const prevBlk = blocks[k];
          if (removedSet.has(prevBlk.el)) continue;
          if (prevBlk.role === "protected-empty") {
            const prevPr = findDirectChild(prevBlk.el, "pPr");
            const prevHasSect = Boolean(prevPr && findDirectChild(prevPr, "sectPr"));
            if (
              !prevHasSect &&
              prevBlk.hasPageBreak &&
              !hasParagraphDrawing(prevBlk.el) &&
              !hasParagraphMath(prevBlk.el)
            ) {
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
        if (isAiMode) aiPageBreakCount++;
      } else if (!isStandardMode) {
        removeDirectChildren(pPr, "pageBreakBefore");
        if (afterSectionBreak) {
          stripLeadingPageBreakRuns(el);
        }
      }

      const beforeTwip =
        wantsPageBreak || blk.index === 0 || afterSectionBreak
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

      if (!h1HasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
      } else if (!findDirectChild(pPr, "spacing") && !h1StyleHasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
      }
      const allowCenteredFrontMatter =
        rule.headings.h1Center ||
        (Boolean(rule.pageNumbering?.frontMatterRoman) &&
          rule.hasCoverPage !== false &&
          isFrontMatterTitle);
      const enforcedH1Align = rule.headings.h1Center
        ? "center"
        : allowCenteredFrontMatter
          ? "center"
          : (aiRequestedAlign ?? h1Align);
      setAlignment(doc, pPr, enforcedH1Align);

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", "0");

      if (!isStandardMode && rule.headings.h1Uppercase) {
        uppercaseParagraphText(el);
      }

      const preserveH1Italics = !isApaCap && hasPartialInlineItalic(el);
      if (stylesDoc) {
        clearRunStyleOverrides(el, { preserveExplicitItalic: preserveH1Italics });
      } else {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: h1HalfPt,
          color: h1Color,
          bold: h1Bold,
          ...(preserveH1Italics ? {} : { italic: false }),
          caps: Boolean(rule.headings.h1Uppercase),
        });
      }

      prevWasBabOnly = BAB_ONLY_RE.test(txt);
      fixPrevWasHeading = true;
      continue;
    }

    prevWasBabOnly = false;

    // G. Heading 2, 3, 4, 5
    if (blk.role === "h2" || blk.role === "h3" || blk.role === "h4" || blk.role === "h5") {
      const hNum = blk.role === "h2" ? 2 : blk.role === "h3" ? 3 : blk.role === "h4" ? 4 : 5;
      if (!autoCorrect) {
        if (
          /^heading\s*[1-9]/i.test(blk.pStyleVal) ||
          getWAttr(findDirectChild(pPr, "outlineLvl"), "val") !== null
        ) {
          applyRunFormatting(doc, el, { font });
        }
        const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
        if (blk.role === "h2") {
          currentSectionLeftIndent = headingIndent.visualLeftTwip;
        } else {
          currentSectionLeftIndent = rule.headings.indentBodyUnderSubheadings
            ? headingIndent.leftTwip
            : headingIndent.visualLeftTwip;
        }
        fixPrevWasHeading = true;
        continue;
      }

      const ps = getOrCreateOrderedChild(doc, pPr, "pStyle", PPR_SEQUENCE);
      setWAttr(ps, "val", `Heading${hNum}`);
      if (!isStandardMode) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      if (isAiMode) {
        const subAfterSectionBreak = isImmediatelyAfterSectionBreak(
          blocks,
          bIdx,
          removedSet
        );
        const subHasExistingBreak = hasPrecedingManualOrSectionBreak(
          blocks,
          bIdx,
          removedSet,
          true
        );
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
        if (
          aiDec?.pageBreakBefore === true &&
          !subHasExistingBreak &&
          blk.index > 0
        ) {
          const pbb = getOrCreateOrderedChild(doc, pPr, "pageBreakBefore", PPR_SEQUENCE);
          removeWAttr(pbb, "val");
          aiPageBreakCount++;
        } else {
          removeDirectChildren(pPr, "pageBreakBefore");
          if (subAfterSectionBreak) {
            stripLeadingPageBreakRuns(el);
          }
        }
      } else if (!isStandardMode) {
        removeDirectChildren(pPr, "pageBreakBefore");
      }

      const isApaHierarchy = rule.id === "apa-standar" || isApaCap;
      const leftIndent =
        isApaHierarchy || hNum === 2 || hNum === 5
          ? 0
          : hNum === 3
          ? !isH3Italic && rule.headings.indentSubheadings
            ? 340
            : 0
          : rule.headings.indentSubheadings
          ? 680
          : 0;

      const isBold = !isApaHierarchy && hNum === 4 && rule.headings.indentSubheadings ? false : true;
      const isItalic = (isH3Italic && hNum === 3) || (isApaHierarchy && hNum === 5);
      const headingSize =
        hNum === 2 ? h2HalfPt : hNum === 4 ? h4HalfPt : h3HalfPt;

      const beforeTwip =
        rule.spaceAfterPt === 0 ? 0 : hNum === 2 ? 200 : hNum === 3 ? 160 : 120;
      const afterTwip = rule.spaceAfterPt === 0 ? 0 : 80;

      const styleHasNumPr = Boolean(
        resolveStyleProp(styleCtx, `Heading${hNum}`, "hasNumPr") ||
          resolveStyleProp(styleCtx, blk.pStyleVal, "hasNumPr")
      );
      const hasOutlineNumPr = getActiveNumPrInfo(pPr) !== null || styleHasNumPr;
      const headingFirstLineTwip = isApaHierarchy && hNum >= 4 ? firstLineTwip : 0;

      if (!hasOutlineNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
        setIndent(doc, pPr, { left: leftIndent, firstLine: headingFirstLineTwip });
      } else if (!findDirectChild(pPr, "spacing") && !styleHasNumPr) {
        setSpacing(doc, pPr, lineTwip, beforeTwip, afterTwip);
      }
      setAlignment(doc, pPr, aiRequestedAlign ?? "left");
      const headingIndent = getHeadingIndentTwips(blk, styleCtx, numberingMap);
      currentSectionLeftIndent =
        hNum === 2
          ? headingIndent.visualLeftTwip
          : rule.headings.indentBodyUnderSubheadings
            ? headingIndent.leftTwip
            : headingIndent.visualLeftTwip;

      const ol = getOrCreateOrderedChild(doc, pPr, "outlineLvl", PPR_SEQUENCE);
      setWAttr(ol, "val", String(hNum - 1));

      const preserveSubItalics = !isItalic && hasPartialInlineItalic(el);
      if (stylesDoc) {
        clearRunStyleOverrides(el, { preserveExplicitItalic: preserveSubItalics });
      } else {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: headingSize,
          color: "000000",
          bold: isBold,
          ...(preserveSubItalics ? {} : { italic: isItalic }),
          caps: false,
        });
      }
      fixPrevWasHeading = true;
      continue;
    }

    // Semua blok di bawah ini bukan heading -> pastikan tidak tertinggal pStyle Heading* kotor (mode Auto-Correct ON)
    if (autoCorrect) {
      clearHeadingStyle(pPr);
    }

    // H. Daftar Pustaka / References / Works Cited / Bibliography
    if (blk.role === "bibliography") {
      fixPrevWasHeading = false;
      if (!autoCorrect) {
        applyRunFormatting(doc, el, { font });
        continue;
      }
      removeDirectChildren(pPr, "pageBreakBefore");
      const bibLineTwip = Math.round(
        (rule.bibliography?.lineSpacing ?? (rule.lineSpacing >= 2 ? 2.0 : 1.15)) * 240
      );
      const bibAfterTwip = Math.round((rule.bibliography?.spaceAfterPt ?? 6) * 20);
      const bibHalfPt = Math.round(
        (rule.bibliography?.fontSizePt ?? rule.fontSizePt) * 2
      );

      if (isBibCategorySubLabel(txt, origParaBold)) {
        const origSubBold = isParagraphBold(
          el,
          resolveStyleProp(styleCtx, blk.pStyleVal, "bold") ?? false
        );
        setSpacing(
          doc,
          pPr,
          bibLineTwip,
          Math.min(120, Math.max(40, bibAfterTwip)),
          bibAfterTwip
        );
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
        setAlignment(doc, pPr, "left");
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: bibHalfPt,
          color: "000000",
          ...(origSubBold ? { bold: true } : {}),
          caps: false,
        });
        continue;
      }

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

    // I. Caption Tabel / Gambar, Sumber Tabel & APA Caption Title / Note
    if (blk.role === "caption" || blk.role === "caption-cont") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      if (specialRole === "table_source") {
        removeDirectChildren(pPr, "keepNext");
        setSpacing(
          doc,
          pPr,
          Math.min(lineTwip, 276),
          40,
          Math.max(40, spaceAfterTwip)
        );
        setIndent(doc, pPr, { left: 0, firstLine: 0 });
        setAlignment(doc, pPr, aiRequestedAlign ?? "left");
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: captionHalfPt,
          color: "000000",
          bold: false,
          ...(isApaCap ? { italic: false } : {}),
          caps: false,
        });
        if (/^Sumber\s*:/i.test(txt)) {
          applyPrefixItalicFormatting(doc, el, /^Sumber\s*:/i, {
            preserveExistingItalics: !isApaCap,
          });
        }
        continue;
      }

      if (
        !isStandardMode &&
        (specialRole === "caption_table" || isApaCap || /^(Tabel|Table)\b/i.test(txt))
      ) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      } else if (
        !isStandardMode &&
        specialRole === "caption_figure" &&
        blocks[bIdx + 1] &&
        aiSpecialRoleMap.get(blocks[bIdx + 1].el) === "table_source"
      ) {
        getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      }
      if (isAiMode) {
        getOrCreateOrderedChild(doc, pPr, "keepLines", PPR_SEQUENCE);
      }
      setSpacing(doc, pPr, isApaCap ? lineTwip : 276, isApaCap ? 0 : 80, isApaCap ? 0 : 80);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? (isApaCap ? "left" : "center"));
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: true,
        ...(isApaCap ? { italic: false } : {}),
        caps: false,
      });
      continue;
    }

    if (blk.role === "apa-caption-title") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      getOrCreateOrderedChild(doc, pPr, "keepNext", PPR_SEQUENCE);
      setSpacing(doc, pPr, lineTwip, 0, 0);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? "left");
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: false,
        italic: true,
        caps: false,
      });
      continue;
    }

    if (blk.role === "apa-note") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      setSpacing(doc, pPr, lineTwip, 0, 0);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? "left");
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: captionHalfPt,
        color: "000000",
        bold: false,
        caps: false,
      });
      applyPrefixItalicFormatting(doc, el, /^Note\./i);
      continue;
    }

    // J. Blok Tanda Tangan & Halaman Pengesahan
    if (blk.role === "signature") {
      fixPrevWasHeading = false;
      if (!autoCorrect) continue;
      const existingJc =
        getWAttr(findDirectChild(pPr, "jc"), "val") ??
        resolveStyleProp(styleCtx, blk.pStyleVal, "jc") ??
        "left";
      const looksLikeRealSig =
        (STRICT_SIGNATURE_DATE_RE.test(txt) || STRICT_SIGNATURE_LABEL_RE.test(txt)) &&
        !isAllCapsInstitutionOrTitle(txt, blk.hasSoftBreak);
      const targetSigJc =
        existingJc === "center"
          ? "center"
          : existingJc === "right" || looksLikeRealSig
          ? "right"
          : existingJc;
      const sigLineTwip =
        origCoverLine > 0 ? Math.min(origCoverLine, lineTwip) : Math.min(276, lineTwip);
      const sigBef = origCoverBeforeAttr !== null ? Number(origCoverBeforeAttr) : 20;
      const sigAft = origCoverAfterAttr !== null ? Number(origCoverAfterAttr) : 40;
      const origSigSz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
      const sigHalfPt = origSigSz && origSigSz < bodyHalfPt ? origSigSz : bodyHalfPt;
      setSpacing(doc, pPr, sigLineTwip, sigBef, sigAft);
      setIndent(doc, pPr, { left: 0, firstLine: 0 });
      setAlignment(doc, pPr, targetSigJc);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: sigHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    // K. List bawaan Word, list manual, & item definisi ber-lead-in bold
    if (blk.role === "list") {
      fixPrevWasHeading = false;
      if (!autoCorrect) {
        applyRunFormatting(doc, el, {
          font,
          sizeHalfPt: bodyHalfPt,
          color: "000000",
        });
        continue;
      }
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

    // L. Paragraf Isi Standar / Quote / Front-Matter Body
    const isFirstAfterHeading = fixPrevWasHeading;
    fixPrevWasHeading = false;

    if (specialRole === "quote") {
      setSpacing(doc, pPr, Math.min(lineTwip, 276), 80, 80);
      setIndent(doc, pPr, { left: currentSectionLeftIndent + 720, firstLine: 0 });
      setAlignment(doc, pPr, aiRequestedAlign ?? bodyAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    const isCompactNoSpacingPara =
      inCompactFrontMatterSheet || /^no\s*spacing$/i.test(blk.pStyleVal.trim());
    const compactParaLineTwip =
      origCoverLine > 0 ? Math.min(origCoverLine, lineTwip) : Math.min(276, lineTwip);
    const compactParaBefTwip =
      origCoverBeforeAttr !== null ? Number(origCoverBeforeAttr) : 0;
    const compactParaAftTwip =
      origCoverAfterAttr !== null ? Number(origCoverAfterAttr) : 0;
    const origBodySz = getExplicitParaSizeHalfPt(el, blk.pStyleVal, styleCtx);
    const compactHalfPt =
      origBodySz && origBodySz < bodyHalfPt ? origBodySz : bodyHalfPt;

    if (specialRole === "front_matter_body") {
      const targetAlign = aiRequestedAlign ?? bodyAlign;
      setSpacing(
        doc,
        pPr,
        isCompactNoSpacingPara ? compactParaLineTwip : lineTwip,
        isCompactNoSpacingPara ? compactParaBefTwip : 0,
        isCompactNoSpacingPara ? compactParaAftTwip : spaceAfterTwip
      );
      setIndent(doc, pPr, {
        left: 0,
        firstLine: targetAlign === "center" ? 0 : firstLineTwip,
      });
      setAlignment(doc, pPr, targetAlign);
      applyRunFormatting(doc, el, {
        font,
        sizeHalfPt: isCompactNoSpacingPara ? compactHalfPt : bodyHalfPt,
        color: "000000",
        caps: false,
      });
      continue;
    }

    const bodySpec = getBodyParagraphLayoutSpec(
      txt,
      blk.hasSoftBreak,
      isFirstAfterHeading,
      rule
    );
    setSpacing(
      doc,
      pPr,
      isCompactNoSpacingPara ? compactParaLineTwip : lineTwip,
      isCompactNoSpacingPara ? compactParaBefTwip : 0,
      isCompactNoSpacingPara ? compactParaAftTwip : spaceAfterTwip
    );
    setIndent(doc, pPr, {
      left: currentSectionLeftIndent,
      firstLine: bodySpec.useFirstLineIndent ? firstLineTwip : 0,
    });
    setAlignment(doc, pPr, aiRequestedAlign ?? bodySpec.align);
    applyRunFormatting(doc, el, {
      font,
      sizeHalfPt: isCompactNoSpacingPara ? compactHalfPt : bodyHalfPt,
      color: "000000",
      caps: false,
    });
  }

  if (shouldCheckForeignTerms(rule, blocks, options?.aiAnalysis, options?.mode)) {
    const dominantLang = detectDominantBodyLanguage(blocks, options?.aiAnalysis);
    for (const blk of collectForeignEligibleBlocks(
      blocks,
      isAiMode ? aiSpecialRoleMap : undefined,
      options?.aiAnalysis,
      origParaIndicesMap
    )) {
      if (removedSet.has(blk.el)) continue;
      const origIndices = origParaIndicesMap.get(blk.el) ?? [];
      const finder = buildHybridForeignFinder(
        options?.aiAnalysis,
        origIndices,
        dominantLang,
        blk.role === "caption" || blk.role === "caption-cont"
      );
      aiForeignItalicCount += applyItalicSpansToParagraph(
        doc,
        blk.el,
        blk.pStyleVal,
        styleCtx,
        finder
      );
    }
  }

  for (const emptyP of emptyToRemove) {
    if (emptyP.parentNode === body) {
      body.removeChild(emptyP);
    }
  }

  if (stylesDoc) {
    const headingStylesWithNumPr = new Set<string>();
    for (let level = 1; level <= 4; level++) {
      const headingStyleId = `Heading${level}`;
      if (resolveStyleProp(styleCtx, headingStyleId, "hasNumPr")) {
        headingStylesWithNumPr.add(headingStyleId);
      }
    }
    for (const blk of blocks) {
      const headingStyleId =
        blk.role === "h1"
          ? "Heading1"
          : blk.role === "h2"
            ? "Heading2"
            : blk.role === "h3"
              ? "Heading3"
              : blk.role === "h4"
                ? "Heading4"
                : null;
      if (
        headingStyleId &&
        getActiveNumPrInfo(findDirectChild(blk.el, "pPr")) !== null
      ) {
        headingStylesWithNumPr.add(headingStyleId);
      }
    }
    syncStylesXml(stylesDoc, rule, autoCorrect, headingStylesWithNumPr);
  }

  // Jalankan Self-Healing XML Verifier final pada document.xml & styles.xml sebelum ditulis ke arsip .docx
  verifyAndHealDocxXml(doc, stylesDoc, rule, {
    autoCorrect,
    mode: effectiveMode,
  });

  // Pastikan setiap <w:t> dengan spasi tepi memiliki xml:space="preserve"
  preserveAllWhitespaceInDoc(doc);
  zip.file("word/document.xml", serializer.serializeToString(doc), {
    createFolders: false,
  });

  if (stylesDoc) {
    preserveAllWhitespaceInDoc(stylesDoc);
    zip.file("word/styles.xml", serializer.serializeToString(stylesDoc), {
      createFolders: false,
    });
  }

  // Rapikan font & ukuran pada header & footer (hanya mode Auto-Correct ON non-Standar; Mode Standar/Murni menjaga header/footer asli)
  if (autoCorrect && !isStandardMode) {
    for (const name of Object.keys(zip.files)) {
      if (/^word\/(header|footer)\d*\.xml$/i.test(name)) {
        const part = zip.file(name);
        if (!part) continue;
        const hfDoc = parser.parseFromString(await part.async("text"), "application/xml");
        if (hfDoc.getElementsByTagName("parsererror").length === 0) {
          normalizeHeaderFooterXml(
            hfDoc,
            font,
            pnHalfPt,
            /^word\/footer\d*\.xml$/i.test(name)
          );
          zip.file(name, serializer.serializeToString(hfDoc), {
            createFolders: false,
          });
        }
      }
    }
  }

  // Rapikan font catatan kaki pada word/footnotes.xml sambil menjaga superscript FootnoteReference
  const fnPart = autoCorrect ? zip.file("word/footnotes.xml") : null;
  if (fnPart) {
    const fnDoc = parser.parseFromString(await fnPart.async("text"), "application/xml");
    if (fnDoc.getElementsByTagName("parsererror").length === 0) {
      normalizeFootnotesXml(fnDoc, font);
      zip.file("word/footnotes.xml", serializer.serializeToString(fnDoc), {
        createFolders: false,
      });
    }
  }

  await ensureSettingsUpdateFields(zip, parser, serializer);

  // Hapus entri folder kosong di arsip ZIP (rekomendasi skill docx agar aman untuk co-editing Word/cloud)
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || name.endsWith("/")) {
      delete zip.files[name];
    }
  }

  const remainingEditorialWarnings = (
    options?.aiAnalysis?.editorialWarnings ?? []
  ).filter((_w, idx) => !appliedPromotedWarningIndices.has(idx));

  options?.onStats?.({
    mode: isStandardMode ? "standard" : "ai",
    headingStructureCount: aiHeadingStructureCount,
    pageBreakCount: aiPageBreakCount,
    numberingFixCount: aiNumberingFixCount,
    typoFixedCount: aiTypoFixedCount,
    foreignItalicCount: aiForeignItalicCount,
    appliedStructureCount: aiHeadingStructureCount,
    appliedPageBreakCount: aiPageBreakCount,
    appliedPatchCount: aiNumberingFixCount + aiTypoFixedCount,
    appliedItalicCount: aiForeignItalicCount,
    appliedPatches: appliedPatchesList,
    remainingEditorialWarnings,
  });

  return await zip.generateAsync({
    type: "blob",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    compression: "DEFLATE",
    compressionOptions: { level: 6 },
  });
}

const SETTINGS_REL_TYPE =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
const SETTINGS_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";

async function ensureSettingsUpdateFields(
  zip: JSZip,
  parser: DOMParser,
  serializer: XMLSerializer
): Promise<void> {
  const existing = zip.file("word/settings.xml");
  let settingsDoc: Document;
  if (existing) {
    const parsed = parser.parseFromString(await existing.async("text"), "application/xml");
    settingsDoc =
      parsed.getElementsByTagName("parsererror").length === 0
        ? parsed
        : parser.parseFromString(`<w:settings xmlns:w="${W_NS}"/>`, "application/xml");
  } else {
    settingsDoc = parser.parseFromString(
      `<w:settings xmlns:w="${W_NS}"/>`,
      "application/xml"
    );
  }

  const root = settingsDoc.documentElement;
  if (root) {
    const uf = getOrCreateOrderedChild(
      settingsDoc,
      root,
      "updateFields",
      SETTINGS_SEQUENCE
    );
    setWAttr(uf, "val", "true");
    sortChildrenBySequence(root, SETTINGS_SEQUENCE);
    zip.file("word/settings.xml", serializer.serializeToString(settingsDoc), {
      createFolders: false,
    });
  }

  // Pastikan relationship & Content-Type untuk word/settings.xml terdaftar
  const relsFile = zip.file("word/_rels/document.xml.rels");
  if (relsFile) {
    const relsDoc = parser.parseFromString(await relsFile.async("text"), "application/xml");
    if (relsDoc.getElementsByTagName("parsererror").length === 0) {
      const rels = Array.from(relsDoc.getElementsByTagName("Relationship"));
      const hasSettingsRel = rels.some(
        (rel) =>
          rel.getAttribute("Type") === SETTINGS_REL_TYPE ||
          /settings\.xml$/i.test(rel.getAttribute("Target") ?? "")
      );
      if (!hasSettingsRel) {
        let maxRid = 0;
        for (const rel of rels) {
          const m = /^rId(\d+)$/i.exec(rel.getAttribute("Id") ?? "");
          if (m) maxRid = Math.max(maxRid, Number(m[1]));
        }
        const newRel = relsDoc.createElementNS(RELS_NS, "Relationship");
        newRel.setAttribute("Id", `rId${maxRid + 1}`);
        newRel.setAttribute("Type", SETTINGS_REL_TYPE);
        newRel.setAttribute("Target", "settings.xml");
        relsDoc.documentElement.appendChild(newRel);
        zip.file("word/_rels/document.xml.rels", serializer.serializeToString(relsDoc), {
          createFolders: false,
        });
      }
    }
  }

  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    const ctDoc = parser.parseFromString(await ctFile.async("text"), "application/xml");
    if (ctDoc.getElementsByTagName("parsererror").length === 0) {
      const overrides = Array.from(ctDoc.getElementsByTagName("Override"));
      const hasSettingsOv = overrides.some(
        (ov) => ov.getAttribute("PartName") === "/word/settings.xml"
      );
      if (!hasSettingsOv) {
        const ov = ctDoc.createElementNS(CT_NS, "Override");
        ov.setAttribute("PartName", "/word/settings.xml");
        ov.setAttribute("ContentType", SETTINGS_CONTENT_TYPE);
        ctDoc.documentElement.appendChild(ov);
        zip.file("[Content_Types].xml", serializer.serializeToString(ctDoc), {
          createFolders: false,
        });
      }
    }
  }
}

export const fixDocx = autoFixDocx;
