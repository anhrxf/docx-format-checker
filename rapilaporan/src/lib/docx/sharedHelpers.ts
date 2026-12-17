import { type FormatRule } from "@/types/format";
import { PPR_SEQUENCE, ResolvedStyleContext, W_NS, cmToTwip, findDirectChild, findDirectChildren, getActiveNumPrInfo, getOrCreateOrderedChild, getParagraphText, getParagraphVisibleRuns, getWAttr, hasExplicitPageBreak, hasParagraphDrawing, hasParagraphMath, isParagraphBold, removeDirectChildren, resolveStyleProp, setWAttr } from "../ooxml";
import { BlockRole, ClassifiedBlock, TEMPLATE_NOTE_RE, TEMPLATE_PLACEHOLDER_RE, NumberingLevelSpec, classifyDocumentBlocks, isManualListText } from "../docxClassifier";
import { type AiEditorialWarning, type AiTextPatch } from "../aiAnalyzerTypes";

export const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

export const RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

export const BAB_ONLY_RE = /^BAB\s+[IVXLCDM0-9]+\s*$/i;

export const BIB_HEADING_RE =
  /^(?:(?:\d+|[IVXLCDM]+)\.?\s+)?(DAFTAR PUSTAKA|DAFTAR REFERENSI|REFERENSI|REFERENCES|WORKS CITED|BIBLIOGRAPHY)\s*:?\s*$/i;

export const FRONT_MATTER_HEADING_RE =
  /^(?:(?:(?:\d+|[IVXLCDM]+)\.?\s+)?(?:KATA\s+PENGANTAR|PRAKATA|INTISARI|ABSTRAK|ABSTRACT|RINGKASAN|EXECUTIVE\s+SUMMARY|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|DAFTAR\s+(?:ISI|TABEL|GAMBAR|RUMUS|LAMPIRAN|SINGKATAN|SIMBOL|ISTILAH|GLOSARIUM)|TABLE\s+OF\s+CONTENTS|MOTTO(?:\s+HIDUP|\s+PENULIS)?|PERSEMBAHAN|UCAPAN\s+TERIMA\s+KASIH))\s*:?\s*$/i;

export const PROTECTED_TOP_LEVEL_HEADING_RE =
  /^(?:(?:(?:\d+|[IVXLCDM]+)\.?\s+)?(?:DAFTAR\s+(?:PUSTAKA|REFERENSI|ISI|TABEL|GAMBAR|RUMUS|LAMPIRAN|SINGKATAN|SIMBOL|ISTILAH)|REFERENSI|BIBLIOGRAPHY|REFERENCES|WORKS\s+CITED|KATA\s+PENGANTAR|PRAKATA|INTISARI|ABSTRAK|ABSTRACT|RINGKASAN|GLOSARIUM|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|MOTTO(?:\s+HIDUP|\s+PENULIS)?|PERSEMBAHAN|UCAPAN\s+TERIMA\s+KASIH|LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?(?:\s*[:.\-–—]\s*[^\n.]{1,80})?)\s*:?\s*$|BAB\s+[IVXLCDM0-9]+(?:\s*[:.\-–—]?\s+[^\n.]{1,80})?\s*\.?\s*$)/i;

export function isBibCategorySubLabel(txt: string, isBold = false): boolean {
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

export const BAB_PROSE_EXPLANATION_VERB_RE =
  /\b(?:berisi|menjelaskan|membahas|menguraikan|memuat|memaparkan|terdiri\s+dari)\b/i;

export const DAFTAR_LAMPIRAN_ITEM_RE =
  /^LAMPIRAN\s+(?:\d+|[A-Z])\s*[:.\-]/i;

export function isBabProseOutlineText(txt: string): boolean {
  const clean = txt.trim();
  if (!clean || BAB_ONLY_RE.test(clean)) return false;
  if (!/^BAB\s+(?:\d+|[IVXLCDM]+)\b/i.test(clean)) return false;
  return BAB_PROSE_EXPLANATION_VERB_RE.test(clean) || /\.\s*$/.test(clean);
}

export function getOriginalShortHeadingLevel(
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
  if (isBabProseOutlineText(trimmed)) return 0;
  if (isCoverClosingParagraphText(trimmed)) return 0;
  if (/[.!?]$/.test(trimmed)) return 0;
  if (/^\s*(?:todo|fixme|catatan|note|wip)\s*:/i.test(trimmed)) return 0;
  const words = trimmed.split(/\s+/);
  if (words.length > 16 || (trimmed.match(/,/g) ?? []).length >= 3) return 0;
  return level;
}

export function hasTextboxContent(p: Element): boolean {
  const all = p.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    if (all[i].localName === "txbxContent") return true;
  }
  return false;
}

export function isProtectedTopHeadingText(txt: string): boolean {
  const clean = txt.trim();
  if (!clean || clean.length > 100) return false;
  if (
    isBabProseOutlineText(clean) ||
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

export function isCoverClosingParagraphText(txt: string): boolean {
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

export function stripLeadingPageBreakRuns(p: Element): void {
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

function hasTrailingManualPageBreakRun(p: Element): boolean {
  let sawTrailingBreak = false;
  for (let i = 0; i < p.childNodes.length; i++) {
    const ch = p.childNodes[i];
    if (ch.nodeType !== 1) continue;
    const el = ch as Element;
    if (el.localName !== "r") continue;
    for (let j = 0; j < el.childNodes.length; j++) {
      const rc = el.childNodes[j];
      if (rc.nodeType !== 1) continue;
      const rcEl = rc as Element;
      if (rcEl.localName === "br" && getWAttr(rcEl, "type") === "page") {
        sawTrailingBreak = true;
      } else if (
        (rcEl.localName === "t" && (rcEl.textContent ?? "").trim().length > 0) ||
        rcEl.localName === "drawing" ||
        rcEl.localName === "pict"
      ) {
        sawTrailingBreak = false;
      }
    }
  }
  return sawTrailingBreak;
}

export function hasPrecedingManualOrSectionBreak(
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
    if (prev.el.localName === "p") {
      if (isEmptyLike && hasExplicitPageBreak(prev.el)) {
        if (includeEmptyManualBreakSpacer) {
          return true;
        }
        continue;
      }
      if (!isEmptyLike && hasTrailingManualPageBreakRun(prev.el)) {
        return true;
      }
    }
    if (isEmptyLike) {
      continue;
    }
    return false;
  }
  return false;
}

export function hasInlinePageBreakBeforeText(p: Element): boolean {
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

export function getExplicitParaSizeHalfPt(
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

export function isImmediatelyAfterSectionBreak(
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

export function computeTocLeftTwip(rawText: string, existingLeftTwip: number): number {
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

export function isLikelyTocTable(tbl: Element, prevNonEmptyRole?: BlockRole): boolean {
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

export function isStrictDataTable(tbl: Element): boolean {
  const rows = findDirectChildren(tbl, "tr");
  return (
    rows.length >= 2 &&
    rows.some((row) => findDirectChildren(row, "tc").length >= 2)
  );
}

export function refineClassifiedBlocks(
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
    if ((blk.role === "body" || blk.role === "caption-cont") && blk.el.localName === "p") {
      const pPr = findDirectChild(blk.el, "pPr");
      if (pPr && getActiveNumPrInfo(pPr) !== null) {
        blk.role = "list";
        continue;
      }
      if (blk.role === "caption-cont") continue;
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

export function getClassifiedBlocks(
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

export function getHeadingIndentTwips(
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

export function isColonLabelText(txt: string): boolean {
  return (
    /^[A-Za-z0-9_ ()/.-]{2,42}:\s+\S/.test(txt) &&
    txt.length < 115 &&
    !/[.!?]\s+[A-Z]/.test(txt)
  );
}

export function isCodeItemTitleText(txt: string): boolean {
  return /^[A-Z]\d{1,2}\.\s+\S/.test(txt) && txt.length < 120;
}

export function getBodyParagraphLayoutSpec(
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
  const isShortCodeTitle = isCodeItemTitleText(txt);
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

export const WP_NS =
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";

export const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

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

export function getEffectivePaperDims(rule: FormatRule): { w: number; h: number } {
  if (rule.customPaperTwip && rule.customPaperTwip.w > 0 && rule.customPaperTwip.h > 0) {
    return { w: rule.customPaperTwip.w, h: rule.customPaperTwip.h };
  }
  return rule.paper === "Letter"
    ? { w: 12240, h: 15840 }
    : { w: 11906, h: 16838 };
}

export function isDarkHexFill(hex: string): boolean {
  const clean = hex.replace(/[^0-9A-Fa-f]/g, "");
  if (clean.length !== 6) return false;
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  return 0.299 * r + 0.587 * g + 0.114 * b < 135;
}

export function getContentWidthTwip(rule: FormatRule): number {
  const paper = getEffectivePaperDims(rule);
  return Math.max(
    3600,
    Math.round(paper.w - cmToTwip(rule.marginsCm.left) - cmToTwip(rule.marginsCm.right))
  );
}

export function getTableTargetWidthTwip(rule: FormatRule): number {
  const printable = getContentWidthTwip(rule);
  if (rule.columns === 2) {
    const gap = cmToTwip(rule.columnGapCm ?? 0.64);
    return Math.max(2400, Math.floor((printable - gap) / 2));
  }
  return printable;
}

export function syncTocRightTabStops(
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

export type ManualListMarkerKind = "decimal" | "alpha" | "roman" | "bullet";

export interface ManualListMarkerInfo {
  marker: string;
  kind: ManualListMarkerKind;
}

const EXTRACT_ROMAN_MARKER_RE = /^(?:i{1,3}|iv|vi{0,3}|ix|x|xi{0,2})[.)]$/;
const EXTRACT_LIST_PREFIX_RE =
  /^\s*(?:([•●○▪▫])\s*\S|(\d{1,2}[.)]|(?:i{1,3}|iv|vi{0,3}|ix|x|xi{0,2})[.)]|[a-zA-Z][.)]|[-–—*])\s+\S)/;
const EXTRACT_MARKER_TOKEN_RE =
  /^\s*([•●○▪▫]|\d{1,2}[.)]|(?:i{1,3}|iv|vi{0,3}|ix|x|xi{0,2})[.)]|[a-zA-Z][.)]|[-–—*])/;

export function extractManualListMarker(txt: string): ManualListMarkerInfo | null {
  const clean = txt.trim();
  if (!clean || !isManualListText(clean)) return null;
  if (!EXTRACT_LIST_PREFIX_RE.test(clean)) return null;
  const m = EXTRACT_MARKER_TOKEN_RE.exec(clean);
  if (!m) return null;
  const marker = m[1];
  let kind: ManualListMarkerKind;
  if (/^[•●○▪▫–—\-*]$/.test(marker)) {
    kind = "bullet";
  } else if (/^\d/.test(marker)) {
    kind = "decimal";
  } else if (EXTRACT_ROMAN_MARKER_RE.test(marker)) {
    kind = "roman";
  } else {
    kind = "alpha";
  }
  return { marker, kind };
}

export function computeListParagraphGeometry(params: {
  baseLeftTwip: number;
  ilvl: number;
  markerText?: string | null;
}): {
  textLeftTwip: number;
  hangingTwip: number;
  markerOffsetTwip: number;
} {
  const clampedLevel = Math.max(0, Math.min(4, params.ilvl));
  const cleanMarker = (params.markerText ?? "").trim();
  const hangingTwip = cleanMarker.length >= 3 ? 420 : 360;
  const markerOffsetTwip = 360 + clampedLevel * 360;
  const textLeftTwip = params.baseLeftTwip + markerOffsetTwip + hangingTwip;
  return {
    textLeftTwip,
    hangingTwip,
    markerOffsetTwip,
  };
}

export function setSingleLeftTabStop(
  doc: Document,
  pPr: Element,
  posTwip: number
): void {
  removeDirectChildren(pPr, "tabs");
  const tabsEl = getOrCreateOrderedChild(doc, pPr, "tabs", PPR_SEQUENCE);
  const tabEl = doc.createElementNS(W_NS, "w:tab");
  setWAttr(tabEl, "val", "left");
  setWAttr(tabEl, "pos", String(posTwip));
  tabsEl.appendChild(tabEl);
}

export function fitInlineImagesToWidth(p: Element, maxWidthEmu: number): void {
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

export function getEffectiveRunProps(
  r: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext,
  pPrRPr: Element | null = null
): { font: string; sizePt: number; color: string; hasThemeMismatch: boolean } {
  const rPr = findDirectChild(r, "rPr");
  const rStyleVal = (getWAttr(rPr ? findDirectChild(rPr, "rStyle") : null, "val") ?? "").trim();
  const rf = rPr ? findDirectChild(rPr, "rFonts") : null;
  const pRf = pPrRPr ? findDirectChild(pPrRPr, "rFonts") : null;
  const asciiTheme = getWAttr(rf, "asciiTheme") ?? getWAttr(pRf, "asciiTheme");
  const explicitFont =
    getWAttr(rf, "ascii") ??
    getWAttr(rf, "hAnsi") ??
    getWAttr(pRf, "ascii") ??
    getWAttr(pRf, "hAnsi");
  const charStyleFont = rStyleVal ? resolveStyleProp(styleCtx, rStyleVal, "font") : undefined;
  const styleFont = resolveStyleProp(styleCtx, pStyleVal, "font");
  const font = explicitFont ?? charStyleFont ?? styleFont ?? styleCtx.defaultFont;

  const szAttr =
    getWAttr(rPr ? findDirectChild(rPr, "sz") : null, "val") ??
    getWAttr(pPrRPr ? findDirectChild(pPrRPr, "sz") : null, "val");
  const explicitSize = szAttr && Number(szAttr) > 0 ? Number(szAttr) / 2 : undefined;
  const charStyleSize = rStyleVal ? resolveStyleProp(styleCtx, rStyleVal, "sizePt") : undefined;
  const styleSize = resolveStyleProp(styleCtx, pStyleVal, "sizePt");
  const sizePt = explicitSize ?? charStyleSize ?? styleSize ?? styleCtx.defaultSizePt;

  const colEl = rPr ? findDirectChild(rPr, "color") : null;
  const pColEl = pPrRPr ? findDirectChild(pPrRPr, "color") : null;
  const explicitColor = getWAttr(colEl, "val") ?? getWAttr(pColEl, "val");
  const themeColor = getWAttr(colEl, "themeColor") ?? getWAttr(pColEl, "themeColor");
  const charStyleColor = rStyleVal ? resolveStyleProp(styleCtx, rStyleVal, "color") : undefined;
  const styleColor = resolveStyleProp(styleCtx, pStyleVal, "color");
  const color = explicitColor ?? charStyleColor ?? styleColor ?? "000000";

  return {
    font,
    sizePt,
    color,
    hasThemeMismatch: Boolean(asciiTheme || themeColor),
  };
}

export type PageNumberMode = NonNullable<FormatRule["pageNumbering"]>;

export const STRICT_SIGNATURE_DATE_RE =
  /^(?:\[[^\]]+\],\s*(?:\d{1,2}\s+)?\w+\s+\d{4}|[A-Z][a-z]+(?:\s+[A-Z][a-z]+){0,2},\s+(?:(?:\d{1,2}\s+)?(?:Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|January|February|March|April|May|June|July|August|September|October|November|December|\w+)\s+\d{4}|\[[^\]]+\]))\s*$/;

export const STRICT_SIGNATURE_LABEL_RE =
  /^(?:Mengetahui|Menyetujui|Disetujui(?:\s+oleh)?|Diperiksa(?:\s+oleh)?|Disahkan(?:\s+oleh)?|Ketua(?:\s+[A-Za-z .]+)?|Sekretaris|Bendahara|Dekan|Rektor|Kepala(?:\s+[A-Za-z .]+)?|Koordinator|Pembimbing(?:\s+[A-Za-z .]+)?|Dosen\s+Pembimbing|Penguji(?:\s+\d+)?|Penulis|Penyusun|Mahasiswa|Hormat\s+(?:kami|saya)|Yang\s+membuat\s+pernyataan)\s*[,:]?\s*$/i;

export function isAllCapsInstitutionOrTitle(txt: string, hasSoftBreak: boolean): boolean {
  if (!txt || txt !== txt.toUpperCase() || !/[A-Z]{3,}/.test(txt)) return false;
  return (
    hasSoftBreak ||
    /\b(?:SEKOLAH\s+TINGGI|UNIVERSITAS|INSTITUT|POLITEKNIK|FAKULTAS|PROGRAM\s+STUDI|YAYASAN|KEMENTERIAN|BUKU\s+INDUK|SURAT\s+(?:PENGANTAR|PENERIMAAN|KETERANGAN)|LEMBAR|DAFTAR)\b/.test(
      txt
    )
  );
}

export function resolvePageNumberingMode(rule: FormatRule): PageNumberMode {
  if (rule.pageNumbering) {
    if (rule.pageNumbering.position === "chapter-bottom-else-top-right") {
      return {
        ...rule.pageNumbering,
        mode: "kampus",
        restartBodyAtOne: rule.pageNumbering.restartBodyAtOne ?? true,
      };
    }
    return rule.pageNumbering;
  }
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

export type ProcessingMode = "standard" | "ai";

export interface AutoFixStats {
  mode: ProcessingMode;
  headingStructureCount: number;
  pageBreakCount: number;
  numberingFixCount: number;
  typoFixedCount: number;
  foreignItalicCount: number;
  pasteArtifactFixedCount?: number;
  appliedStructureCount?: number;
  appliedPageBreakCount?: number;
  appliedPatchCount?: number;
  appliedItalicCount?: number;
  appliedItalicTerms?: string[];
  appliedPatches?: Array<AiTextPatch & { index: number }>;
  remainingEditorialWarnings?: AiEditorialWarning[];
}

export const COMPACT_SHEET_HEADING_RE =
  /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|JUDUL)|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?)\b/i;

const SIGNATURE_TABLE_KEYWORDS_RE =
  /\b(?:Menyetujui|Mengetahui|Disetujui(?:\s+oleh)?|Disahkan(?:\s+oleh)?|Diperiksa(?:\s+oleh)?|Penyelia|Dosen\s+Pembimbing|Pembimbing\s+(?:I|II|1|2|Lapangan|Akademik)|Pihak\s+Pertama|Pihak\s+Kedua|Ketua\s+Program\s+Studi|Kaprodi|Yang\s+Membuat\s+Pernyataan)\b/i;

export function isSignatureOrApprovalTable(
  tbl: Element,
  contextHeadingText?: string
): boolean {
  const rows = findDirectChildren(tbl, "tr");
  if (rows.length === 0 || rows.length >= 4) return false;

  const rowCells = rows.map((tr) => findDirectChildren(tr, "tc"));
  const maxCols = rowCells.reduce((max, cells) => Math.max(max, cells.length), 0);
  if (maxCols >= 4) return false;

  const rowTexts = rowCells.map((cells) =>
    cells.map((tc) =>
      findDirectChildren(tc, "p")
        .map((p) => getParagraphText(p))
        .join(" ")
        .trim()
    )
  );
  const fullText = rowTexts.flat().join(" ").replace(/\s+/g, " ").trim();
  if (fullText.length > 500) return false;

  if (
    contextHeadingText &&
    /^(?:(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN)|SURAT\s+PERNYATAAN)\b/i.test(
      contextHeadingText.trim()
    )
  ) {
    return rows.length <= 3 && maxCols <= 3;
  }

  if (!fullText) return false;
  if (/\b(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)\b/i.test(fullText)) {
    return true;
  }
  if (!SIGNATURE_TABLE_KEYWORDS_RE.test(fullText)) return false;
  return true;
}

export function isMandatoryChapterBreakHeading(txt: string): boolean {
  const clean = txt.trim();
  if (isBabProseOutlineText(clean)) return false;
  return (
    /^BAB\s+[IVXLCDM0-9]+\b/i.test(clean) ||
    /^CHAPTER\s+(?:[IVXLCDM]+|\d+)\b/i.test(clean) ||
    /^(?:LAMPIRAN|APPENDIX)\b/i.test(clean)
  );
}
