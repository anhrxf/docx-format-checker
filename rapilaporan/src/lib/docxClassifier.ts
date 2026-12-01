import { FormatRule } from "@/types/format";
import {
  ResolvedStyleContext,
  findDirectChild,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasExplicitPageBreak,
  hasParagraphDrawing,
  hasParagraphSoftBreak,
  hasParagraphTab,
  isHiddenTocAnchor,
  isParagraphBold,
  resolveStyleProp,
} from "./ooxml";

export type BlockRole =
  | "cover"
  | "cover-table"
  | "title-repeat"
  | "paper-header"
  | "abstract-heading"
  | "abstract-body"
  | "toc-heading"
  | "toc"
  | "hidden-anchor"
  | "pdf-page-artifact"
  | "h1"
  | "h2"
  | "h3"
  | "h4"
  | "caption"
  | "caption-cont"
  | "signature"
  | "bibliography"
  | "list"
  | "media"
  | "empty"
  | "protected-empty"
  | "table"
  | "body";

export interface ClassifiedBlock {
  index: number;
  el: Element;
  role: BlockRole;
  sectionIndex: number;
  text: string;
  tabText: string;
  pStyleVal: string;
  hasSoftBreak: boolean;
  hasPageBreak: boolean;
  precededBySectionBreak: boolean;
}

const BAB_ONLY_RE = /^BAB\s+[IVX0-9]+\s*$/i;

const KNOWN_H1_RE =
  /^(BAB\s+[IVX0-9]+\b|KATA PENGANTAR|LEMBAR PENGESAHAN|SURAT PERNYATAAN|DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR LAMPIRAN|TABLE OF CONTENTS|DAFTAR PUSTAKA|REFERENCES|WORKS CITED|BIBLIOGRAPHY|LAMPIRAN(?:\s+[A-Z0-9]+)?\b|PENDAHULUAN|LATAR BELAKANG|TINJAUAN PUSTAKA|METODOLOGI(?:\s+PENELITIAN)?|HASIL DAN PEMBAHASAN|PEMBAHASAN|KESIMPULAN|PENUTUP|RINGKASAN EKSEKUTIF|SYSTEM REQUEST)/i;

const TOC_HEADING_RE =
  /^(DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR LAMPIRAN|TABLE OF CONTENTS)\b/i;

const BIB_HEADING_RE =
  /^(DAFTAR PUSTAKA|REFERENCES|WORKS CITED|BIBLIOGRAPHY)\b/i;

const FRONT_MATTER_H1_RE =
  /^(KATA PENGANTAR|ABSTRAK|ABSTRACT|LEMBAR PENGESAHAN|SURAT PERNYATAAN|DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR LAMPIRAN)\s*$/i;

const STANDALONE_ABSTRACT_RE = /^(ABSTRAK|ABSTRACT)\s*:?\s*$/i;
const INLINE_ABSTRACT_RE = /^(ABSTRAK|ABSTRACT|INDEX TERMS|KEYWORDS|KATA KUNCI)\s*[—:\-]/i;

const ROMAN_H1_RE = /^(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)\.\s+[A-Z]/;
const NUMBERED_H1_RE = /^\d{1,2}\.?\s+[A-Z]/;
const DATE_LINE_RE =
  /^\d{1,2}\s+(jan|feb|mar|apr|may|mei|jun|jul|aug|agu|sep|oct|okt|nov|dec|des)[a-z]*\s+\d{4}\b/i;
const H4_TEXT_RE = /^\d+\.\d+\.\d+\.\d+\.?\s+\S/;
const H3_TEXT_RE = /^(?:\d+|[A-Z])\.\d+\.\d+\.?\s+\S/;
const H2_TEXT_RE = /^(?:\d+|[A-Z])\.\d+\.?\s+[A-Z0-9(\[]/;

const TITLE_CASE_H1_WORDS = new Set([
  "introduction",
  "method",
  "methods",
  "methodology",
  "evaluation",
  "discussion",
  "results",
  "results and discussion",
  "conclusion",
  "conclusions",
  "background",
  "abstract",
  "references",
  "works cited",
  "bibliography",
]);

const TOC_DOTS_RE = /\.{3,}\s*([ivxlcdm]+|\d+)\s*$/i;
const TOC_TAB_PAGE_RE = /\t\s*([ivxlcdm]+|\d+)\s*$/i;

const SIGNATURE_RE =
  /^(\[[^\]]+\],\s*\w+\s+\d{4}|[A-Z][a-z]+,\s+\w+\s+\d{4}|Penulis|Penyusun|Mahasiswa)\s*$/i;

export const MANUAL_LIST_RE =
  /^(\d{1,2}[.)]\s+\S|[a-zA-Z][.)]\s+\S|[•●○▪▫]\s*\S|[-–—*]\s+\S)/;

const PERSON_INITIAL_NAME_RE =
  /^[B-Z]\.\s+(?:[A-Z]\.\s+)*[A-Z][a-z]{1,20}(?:\s+(?:[A-Z][a-z]{1,20}|bin|binti|al-[A-Z][a-z]+)){0,4}$/;

export function isManualListText(txt: string): boolean {
  if (!MANUAL_LIST_RE.test(txt)) return false;
  if (PERSON_INITIAL_NAME_RE.test(txt)) return false;
  return true;
}

const CAPTION_PROSE_VERBS_RE =
  /^(Tabel|Table|Gambar|Figure|Fig\.?)\s+([A-Z]\.?\d+|\d+(?:\.\d+)*|[IVX]+)\s+(menunjukkan|memetakan|merangkum|menjelaskan|menggambarkan|memperlihatkan|menyajikan|berikut|di\s+atas|di\s+bawah|adalah|berisi|memuat|merupakan|tersebut|ini|itu|shows|presents|illustrates|summarizes|depicts|displays|lists|below|above|is|are)\b/i;

const CAPTION_PATTERN_RE =
  /^(Tabel|Table|Gambar|Figure|Fig\.?)\s+([A-Z]\.?\d+|\d+(?:\.\d+)*|[IVX]+)(?:\s*[.:–—-]\s*\S|\s+[A-Z0-9(\[]\S*|\s*$)/i;

function isRealCaption(pStyleVal: string, txt: string): boolean {
  const lowerStyle = pStyleVal.toLowerCase();
  if (
    lowerStyle === "caption" ||
    lowerStyle.includes("keterangantabel") ||
    lowerStyle.includes("keterangangambar")
  ) {
    return true;
  }
  if (!txt || txt.length > 180) return false;
  if (CAPTION_PROSE_VERBS_RE.test(txt)) return false;
  return CAPTION_PATTERN_RE.test(txt);
}

function getExplicitHeadingLevel(
  pStyleVal: string,
  outlineLvl: string | null
): 0 | 1 | 2 | 3 | 4 {
  const m = pStyleVal.match(/^(?:heading|judul)\s*([1-4])$/i);
  if (m) return Number(m[1]) as 1 | 2 | 3 | 4;
  if (outlineLvl === "0") return 1;
  if (outlineLvl === "1") return 2;
  if (outlineLvl === "2") return 3;
  if (outlineLvl === "3") return 4;
  return 0;
}

function isTocLine(
  p: Element,
  pStyleVal: string,
  tabTxt: string,
  inTocBlock: boolean
): boolean {
  if (/^toc\d*$/i.test(pStyleVal) || /daftar\s*isi/i.test(pStyleVal)) return true;
  const instrs = p.getElementsByTagNameNS(
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "instrText"
  );
  for (let i = 0; i < instrs.length; i++) {
    if (/\bTOC\b/i.test(instrs[i].textContent ?? "")) return true;
  }
  if (TOC_DOTS_RE.test(tabTxt)) return true;
  if (
    inTocBlock &&
    hasParagraphTab(p) &&
    tabTxt.length < 140 &&
    TOC_TAB_PAGE_RE.test(tabTxt)
  ) {
    return true;
  }
  return false;
}

function isAllCapsHeadingCandidate(txt: string): boolean {
  if (txt.length < 4 || txt.length > 110) return false;
  if (!/[A-Z]{3,}/.test(txt)) return false;
  if (/[a-z]/.test(txt)) return false;
  if (/[.,;?:]$/.test(txt)) return false;
  return true;
}

function looksLikeListLeadIn(txt: string): boolean {
  return (
    txt.endsWith(":") ||
    /\bsebagai berikut\s*\.?$/i.test(txt) ||
    /\bmeliputi\s*\.?$/i.test(txt)
  );
}

function isClearFrontOrBodyStart(txt: string, isBold: boolean): boolean {
  return (
    KNOWN_H1_RE.test(txt) ||
    FRONT_MATTER_H1_RE.test(txt) ||
    STANDALONE_ABSTRACT_RE.test(txt) ||
    TITLE_CASE_H1_WORDS.has(txt.toLowerCase()) ||
    ROMAN_H1_RE.test(txt) ||
    (NUMBERED_H1_RE.test(txt) &&
      !DATE_LINE_RE.test(txt) &&
      txt.length < 85 &&
      !/[.?]$/.test(txt) &&
      (isBold || txt === txt.toUpperCase()))
  );
}

function findPdfPageArtifactIndices(
  bodyChildren: Element[],
  coverEndIdx: number
): Set<number> {
  const out = new Set<number>();
  const pairedCandidates: { idx: number; pNum: number; totalNum: number }[] = [];

  for (let i = coverEndIdx; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];
    if (el.localName !== "p") continue;
    if (hasParagraphDrawing(el)) continue;

    const pPr = findDirectChild(el, "pPr");
    const pStyleVal = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    if (/^(heading|judul|toc)/i.test(pStyleVal)) continue;

    const txt = getParagraphText(el);
    if (!txt || txt.length > 5 || /\s/.test(txt) || !/^\d+$/.test(txt)) continue;

    // 1. Angka halaman tunggal (1..999) tepat sebelum section break (<w:sectPr>)
    if (txt.length <= 3 && !/^(19|20)\d{2}$/.test(txt)) {
      const hasSectHere = Boolean(pPr && findDirectChild(pPr, "sectPr"));
      let nextIsEmptySect = false;
      if (i + 1 < bodyChildren.length && bodyChildren[i + 1].localName === "p") {
        const np = bodyChildren[i + 1];
        const npPr = findDirectChild(np, "pPr");
        nextIsEmptySect =
          !getParagraphText(np) && Boolean(npPr && findDirectChild(npPr, "sectPr"));
      }
      if (hasSectHere || nextIsEmptySect) {
        out.add(i);
        continue;
      }
    }

    // 2. Kumpulkan kandidat "page+total" 3-4 digit hasil konversi PDF (mis. 2735, 2836, 2937, 3038, 3139)
    const m = txt.match(/^(\d{1,2})(\d{2})$/);
    if (m && !/^(19|20)\d{2}$/.test(txt)) {
      const pNum = Number(m[1]);
      const totalNum = Number(m[2]);
      if (pNum >= 1 && totalNum >= pNum && totalNum <= 99) {
        pairedCandidates.push({ idx: i, pNum, totalNum });
      }
    }
  }

  // Deteksi kelompok >= 3 artefak nomor halaman gabungan yang naik konsisten
  if (pairedCandidates.length >= 3) {
    const byKey = new Map<string, typeof pairedCandidates>();
    for (const c of pairedCandidates) {
      for (const k of [`diff:${c.totalNum - c.pNum}`, `tot:${c.totalNum}`]) {
        const arr = byKey.get(k) ?? [];
        arr.push(c);
        byKey.set(k, arr);
      }
    }
    for (const arr of byKey.values()) {
      if (arr.length < 3) continue;
      let inc = 1;
      for (let k = 1; k < arr.length; k++) {
        if (arr[k].pNum > arr[k - 1].pNum) inc++;
      }
      if (inc >= 3) {
        for (const c of arr) out.add(c.idx);
      }
    }
  }

  return out;
}

function isBoldLeadInItem(
  el: Element,
  pStyleVal: string,
  styleCtx: ResolvedStyleContext
): boolean {
  if (/^(heading|judul|caption|toc)/i.test(pStyleVal)) return false;
  const txt = getParagraphText(el);
  if (!txt || txt.length < 45 || isManualListText(txt)) return false;
  if (KNOWN_H1_RE.test(txt) || H2_TEXT_RE.test(txt) || H3_TEXT_RE.test(txt)) {
    return false;
  }

  const runs = getParagraphVisibleRuns(el).filter(
    (r) => getRunText(r).trim().length > 0
  );
  if (runs.length < 2) return false;

  const inheritedBold = resolveStyleProp(styleCtx, pStyleVal, "bold") ?? false;
  const runBold = (r: Element): boolean => {
    const rPr = findDirectChild(r, "rPr");
    const bEl = rPr ? findDirectChild(rPr, "b") : null;
    if (bEl) {
      const v = getWAttr(bEl, "val");
      return v !== "0" && v !== "false";
    }
    return inheritedBold;
  };

  let leadText = "";
  let idx = 0;
  while (idx < runs.length && runBold(runs[idx])) {
    leadText += getRunText(runs[idx]);
    idx++;
  }
  const cleanLead = leadText.trim();
  if (!cleanLead || cleanLead.length > 65 || !/[.:]$/.test(cleanLead)) {
    return false;
  }

  const restText = runs
    .slice(idx)
    .map((r) => getRunText(r))
    .join("")
    .trim();
  return idx < runs.length && !runBold(runs[idx]) && restText.length >= 25;
}

function findBoldLeadInGroupIndices(
  bodyChildren: Element[],
  coverEndIdx: number,
  styleCtx: ResolvedStyleContext
): Set<number> {
  const out = new Set<number>();
  let streak: number[] = [];

  for (let i = coverEndIdx; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];
    if (el.localName !== "p") {
      if (streak.length >= 2) streak.forEach((idx) => out.add(idx));
      streak = [];
      continue;
    }
    if (!getParagraphText(el)) continue;

    const pPr = findDirectChild(el, "pPr");
    const pStyleVal = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    if (isBoldLeadInItem(el, pStyleVal, styleCtx)) {
      streak.push(i);
    } else {
      if (streak.length >= 2) streak.forEach((idx) => out.add(idx));
      streak = [];
    }
  }
  if (streak.length >= 2) streak.forEach((idx) => out.add(idx));
  return out;
}

function findCoverEndIndex(
  bodyChildren: Element[],
  rule: FormatRule,
  styleCtx: ResolvedStyleContext
): number {
  if (rule.hasCoverPage === false) return 0;

  const hasNearbyClosingCoverSect = (startIdx: number): boolean => {
    const limit = Math.min(bodyChildren.length, startIdx + 6);
    for (let j = startIdx + 1; j < limit; j++) {
      const b = bodyChildren[j];
      if (b.localName === "tbl") continue;
      if (b.localName !== "p") return false;
      const bPr = findDirectChild(b, "pPr");
      const bTxt = getParagraphText(b);
      if (bTxt) {
        const bStyle = getWAttr(bPr ? findDirectChild(bPr, "pStyle") : null, "val") ?? "";
        const bBold = isParagraphBold(
          b,
          resolveStyleProp(styleCtx, bStyle, "bold") ?? false
        );
        if (isClearFrontOrBodyStart(bTxt, bBold)) return false;
        if (bTxt.length > 140 && !bBold) return false;
      }
      if (bPr && findDirectChild(bPr, "sectPr")) return true;
    }
    return false;
  };

  let nonEmptyCoverLines = 0;
  for (let i = 0; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];
    if (el.localName === "tbl") {
      // Tabel di halaman cover (mis. tabel "Disusun oleh:") tidak mengakhiri cover
      continue;
    }
    if (el.localName !== "p") continue;

    const pPr = findDirectChild(el, "pPr");
    const hasSect = Boolean(pPr && findDirectChild(pPr, "sectPr"));
    const txt = getParagraphText(el);

    if (hasSect) {
      return i + 1;
    }

    if (!txt) {
      if (hasExplicitPageBreak(el) && nonEmptyCoverLines >= 2) {
        return i + 1;
      }
      continue;
    }

    if (isHiddenTocAnchor(el, txt)) continue;

    const pStyleVal = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    const outlineLvl = getWAttr(pPr ? findDirectChild(pPr, "outlineLvl") : null, "val");
    const explicitLvl = getExplicitHeadingLevel(pStyleVal, outlineLvl);
    const jcVal = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val") ?? "";

    const inheritedBold = resolveStyleProp(styleCtx, pStyleVal, "bold") ?? false;
    const isBold = isParagraphBold(el, inheritedBold);

    // Jika dokumen langsung dimulai dari Daftar Isi / Bab / Abstrak / Front-Matter, berarti tidak ada cover
    if (isClearFrontOrBodyStart(txt, isBold)) {
      return i;
    }

    // Jika baris cover memakai Heading1 tapi di baris pertama (judul cover) atau dekat sectPr cover, lanjutkan sampai sectPr
    if (
      nonEmptyCoverLines >= 1 &&
      explicitLvl === 1 &&
      !hasNearbyClosingCoverSect(i)
    ) {
      return i;
    }

    // Halaman 2 APA / cover yang berakhir dengan pageBreakBefore pada judul ulang atau paragraf isi
    if (
      nonEmptyCoverLines >= 2 &&
      hasExplicitPageBreak(el) &&
      !hasNearbyClosingCoverSect(i)
    ) {
      return i;
    }

    // Jika muncul paragraf naratif panjang (>160 char) setelah setidaknya 2 baris cover dan rata kiri/justify, cover sudah lewat
    if (
      nonEmptyCoverLines >= 2 &&
      txt.length > 160 &&
      jcVal !== "center" &&
      !isBold
    ) {
      return i;
    }

    nonEmptyCoverLines++;
  }

  // Jika tidak pernah bertemu penanda akhir cover, jangan menganggap seluruh dokumen adalah cover
  return 0;
}

export function classifyDocumentBlocks(
  bodyChildren: Element[],
  rule: FormatRule,
  styleCtx: ResolvedStyleContext
): ClassifiedBlock[] {
  const coverEndIdx = findCoverEndIndex(bodyChildren, rule, styleCtx);
  const pdfArtifactIndices = findPdfPageArtifactIndices(bodyChildren, coverEndIdx);
  const boldLeadInIndices = findBoldLeadInGroupIndices(
    bodyChildren,
    coverEndIdx,
    styleCtx
  );
  const firstCoverText =
    coverEndIdx > 0
      ? bodyChildren
          .slice(0, coverEndIdx)
          .map((el) => (el.localName === "p" ? getParagraphText(el) : ""))
          .find((t) => t.length > 0) ?? ""
      : "";

  const blocks: ClassifiedBlock[] = [];
  let sectionIndex = 0;
  let inBibliography = false;
  let inFrontMatter = false;
  let inTocBlock = false;
  let inAbstractBlock = false;
  let inPaperHeader = rule.hasCoverPage === false;
  let prevWasBabOnly = false;
  let prevWasLeadIn = false;
  let prevWasSectionBreak = false;
  let seenFirstBodyOrHeading = false;

  for (let i = 0; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];
    const currSect = sectionIndex;
    const precededBySectionBreak = prevWasSectionBreak;

    if (el.localName === "tbl") {
      const role: BlockRole = i < coverEndIdx ? "cover-table" : "table";
      blocks.push({
        index: i,
        el,
        role,
        sectionIndex: currSect,
        text: "",
        tabText: "",
        pStyleVal: "",
        hasSoftBreak: false,
        hasPageBreak: false,
        precededBySectionBreak,
      });
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      prevWasSectionBreak = false;
      inPaperHeader = false;
      continue;
    }

    if (el.localName !== "p") {
      prevWasSectionBreak = false;
      continue;
    }

    const pPr = findDirectChild(el, "pPr");
    const hasSect = Boolean(pPr && findDirectChild(pPr, "sectPr"));
    if (hasSect) sectionIndex++;

    const pStyleVal = getWAttr(pPr ? findDirectChild(pPr, "pStyle") : null, "val") ?? "";
    const outlineLvl = getWAttr(pPr ? findDirectChild(pPr, "outlineLvl") : null, "val");
    const jcVal = getWAttr(pPr ? findDirectChild(pPr, "jc") : null, "val") ?? "";
    const txt = getParagraphText(el);
    const tabText = getParagraphText(el, { preserveTab: true });
    const hasSoftBreak = hasParagraphSoftBreak(el);
    const hasPageBreak = hasExplicitPageBreak(el);
    const hasDrawing = hasParagraphDrawing(el);

    const push = (role: BlockRole) => {
      blocks.push({
        index: i,
        el,
        role,
        sectionIndex: currSect,
        text: txt,
        tabText,
        pStyleVal,
        hasSoftBreak,
        hasPageBreak,
        precededBySectionBreak,
      });
      prevWasSectionBreak = hasSect;
    };

    if (txt && isHiddenTocAnchor(el, txt)) {
      push("hidden-anchor");
      continue;
    }

    // Halaman Cover
    if (i < coverEndIdx) {
      if (!txt) {
        if (hasSect || hasDrawing || hasPageBreak) {
          push(hasDrawing && !hasSect ? "cover" : "protected-empty");
        } else {
          push("cover");
        }
      } else {
        push("cover");
      }
      continue;
    }

    // Artefak nomor halaman PDF yang tertanam di body
    if (pdfArtifactIndices.has(i)) {
      if (hasSect) {
        push("protected-empty");
      } else {
        push("pdf-page-artifact");
      }
      continue;
    }

    // Paragraf kosong / media-only
    if (!txt) {
      if (hasDrawing) {
        push("media");
      } else if (hasSect || hasPageBreak) {
        push("protected-empty");
        inTocBlock = false;
      } else {
        push("empty");
      }
      continue;
    }

    // APA repeated title tepat setelah halaman cover
    if (
      coverEndIdx > 0 &&
      i === coverEndIdx &&
      firstCoverText &&
      txt.toLowerCase() === firstCoverText.toLowerCase()
    ) {
      push("title-repeat");
      seenFirstBodyOrHeading = true;
      continue;
    }

    // TOC line check
    if (isTocLine(el, pStyleVal, tabText, inTocBlock)) {
      push("toc");
      inPaperHeader = false;
      continue;
    }

    // Jika sedang di TOC block, cek apakah sudah masuk bab berikutnya
    const explicitLvl = getExplicitHeadingLevel(pStyleVal, outlineLvl);
    const inheritedBold = resolveStyleProp(styleCtx, pStyleVal, "bold") ?? false;
    const isBold = isParagraphBold(el, inheritedBold);

    // Paper header (untuk artikel/paper/MLA tanpa cover terpisah)
    if (inPaperHeader) {
      if (INLINE_ABSTRACT_RE.test(txt)) {
        inPaperHeader = false;
        inAbstractBlock = /^ABSTRAK|^ABSTRACT/i.test(txt);
        push("abstract-body");
        continue;
      }
      if (STANDALONE_ABSTRACT_RE.test(txt)) {
        inPaperHeader = false;
        inAbstractBlock = true;
        push("abstract-heading");
        continue;
      }
      const isPaperSectionStart =
        explicitLvl >= 1 ||
        KNOWN_H1_RE.test(txt) ||
        ROMAN_H1_RE.test(txt) ||
        (NUMBERED_H1_RE.test(txt) &&
          !DATE_LINE_RE.test(txt) &&
          txt.length < 90 &&
          !/[.?]$/.test(txt) &&
          (isBold || txt === txt.toUpperCase()));

      if (isPaperSectionStart) {
        inPaperHeader = false;
        // lanjut klasifikasi sebagai heading di bawah
      } else if (txt.length >= 100 && !isBold && jcVal !== "center") {
        // Masuk ke paragraf isi pertama (mis. MLA setelah 4 baris header + judul)
        inPaperHeader = false;
      } else {
        push("paper-header");
        continue;
      }
    }

    // Blok Abstrak pada artikel ilmiah (`Abstract` / `ABSTRAK` + isi + `Keywords:`)
    if (inAbstractBlock) {
      if (INLINE_ABSTRACT_RE.test(txt)) {
        push("abstract-body");
        if (/^(KEYWORDS|INDEX TERMS|KATA KUNCI)\b/i.test(txt)) {
          inAbstractBlock = false;
        }
        continue;
      }
      const isNextHeading =
        explicitLvl >= 1 ||
        KNOWN_H1_RE.test(txt) ||
        ROMAN_H1_RE.test(txt) ||
        (NUMBERED_H1_RE.test(txt) && txt.length < 90 && !/[.?]$/.test(txt));
      if (!isNextHeading && !hasSect) {
        push("abstract-body");
        continue;
      }
      inAbstractBlock = false;
    }

    // Standalone Abstract / Keywords di tengah front-matter atau setelah section break
    if (INLINE_ABSTRACT_RE.test(txt) && txt.length > 25) {
      push("abstract-body");
      continue;
    }

    // Daftar Pustaka
    if (inBibliography) {
      const exitsBib =
        explicitLvl === 1 ||
        /^LAMPIRAN\b/i.test(txt) ||
        (isAllCapsHeadingCandidate(txt) && KNOWN_H1_RE.test(txt));
      if (!exitsBib) {
        push("bibliography");
        continue;
      }
      inBibliography = false;
    }

    // Caption Tabel / Gambar (cek SEBELUM heading supaya "TABLE I. ..." tidak dianggap H1 Romawi)
    if (isRealCaption(pStyleVal, txt)) {
      push("caption");
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      continue;
    }

    // Lanjutan Caption yang terpotong ganti baris dari hasil konversi PDF (mis. "Gambar 5 ... CV" -> "Garuda Sriwijaya Cutting")
    const prevBlock = blocks[blocks.length - 1];
    if (
      prevBlock &&
      prevBlock.role === "caption" &&
      !/[.!?)]$/.test(prevBlock.text) &&
      txt.length < 90 &&
      !isManualListText(txt) &&
      !H2_TEXT_RE.test(txt) &&
      !H3_TEXT_RE.test(txt) &&
      !KNOWN_H1_RE.test(txt) &&
      !isAllCapsHeadingCandidate(txt) &&
      (prevBlock.text.length >= 45 || /\b(CV|PT|UD|dan|atau|di|pada|untuk|dari|yang)$/i.test(prevBlock.text))
    ) {
      push("caption-cont");
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      continue;
    }

    // Bullet simbolik atau list bawaan Word tidak boleh dianggap Heading (mis. "•Penyimpanan..." bertag Heading2)
    const isNativeList =
      findDirectChild(pPr ?? el, "numPr") !== null || /list/i.test(pStyleVal);
    const isBulletSymbol = /^([•●○▪▫]\s*\S|[-–—*]\s+\S)/.test(txt);
    if (isNativeList || isBulletSymbol) {
      push("list");
      seenFirstBodyOrHeading = true;
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      inTocBlock = false;
      continue;
    }

    // Deteksi Heading 1-4: prioritaskan struktur penomoran & judul bab nyata daripada pStyle kotor hasil konversi PDF
    let hLvl: 0 | 1 | 2 | 3 | 4 = 0;
    const isLongSentence =
      txt.length > 130 ||
      (/[.!?]$/.test(txt) && txt.split(/\s+/).length > 10 && !KNOWN_H1_RE.test(txt));

    if (!isLongSentence) {
      if (prevWasBabOnly) {
        hLvl = 1;
      } else if (H4_TEXT_RE.test(txt) && txt.length < 150) {
        hLvl = 4;
      } else if (H3_TEXT_RE.test(txt) && txt.length < 150) {
        hLvl = 3;
      } else if (H2_TEXT_RE.test(txt) && txt.length < 150) {
        hLvl = 2;
      } else if (
        KNOWN_H1_RE.test(txt) &&
        txt.length < 120 &&
        !/[.!?]$/.test(txt)
      ) {
        hLvl = 1;
      } else if (
        STANDALONE_ABSTRACT_RE.test(txt) &&
        rule.hasCoverPage !== false
      ) {
        hLvl = 1;
      } else if (ROMAN_H1_RE.test(txt) && txt.length < 110 && !/[?]$/.test(txt)) {
        hLvl = 1;
      } else if (
        NUMBERED_H1_RE.test(txt) &&
        !DATE_LINE_RE.test(txt) &&
        txt.length < 85 &&
        !prevWasLeadIn &&
        !/[.?]$/.test(txt) &&
        (isBold || txt === txt.toUpperCase() || explicitLvl === 1)
      ) {
        hLvl = 1;
      } else if (
        rule.id === "apa-standar" &&
        isBold &&
        jcVal === "left" &&
        txt.length < 70 &&
        !/[.:?!]$/.test(txt)
      ) {
        // APA Level 2 heading (rata kiri, bold, Title Case seperti "Results and Discussion")
        hLvl = 2;
      } else if (
        isAllCapsHeadingCandidate(txt) &&
        !prevWasLeadIn &&
        (explicitLvl === 1 ||
          explicitLvl === 2 ||
          ((isBold || jcVal === "center" || /\s/.test(txt)) &&
            (isBold || jcVal === "center" || seenFirstBodyOrHeading || i === coverEndIdx)))
      ) {
        hLvl = 1;
      } else if (
        TITLE_CASE_H1_WORDS.has(txt.toLowerCase()) &&
        txt.length < 60 &&
        (isBold || jcVal === "center" || !rule.headings.h1Bold || explicitLvl === 1)
      ) {
        hLvl = 1;
      } else if (explicitLvl >= 1) {
        hLvl = explicitLvl;
      }
    }

    if (hLvl === 1) {
      inTocBlock = TOC_HEADING_RE.test(txt);
      inBibliography = BIB_HEADING_RE.test(txt);
      inFrontMatter = FRONT_MATTER_H1_RE.test(txt);
      seenFirstBodyOrHeading = true;
      prevWasLeadIn = false;

      if (inTocBlock) {
        push("toc-heading");
      } else {
        push("h1");
      }
      prevWasBabOnly = BAB_ONLY_RE.test(txt);
      continue;
    }

    prevWasBabOnly = false;
    inTocBlock = false;

    if (hLvl === 2 || hLvl === 3 || hLvl === 4) {
      seenFirstBodyOrHeading = true;
      prevWasLeadIn = false;
      push(`h${hLvl}` as BlockRole);
      continue;
    }

    // Blok tanda tangan di Kata Pengantar
    if (inFrontMatter && SIGNATURE_RE.test(txt)) {
      push("signature");
      prevWasLeadIn = false;
      continue;
    }

    // List manual bernomor/berhuruf yang bukan heading (mis. "1. Item...", "a) Item...")
    if (isManualListText(txt)) {
      push("list");
      seenFirstBodyOrHeading = true;
      prevWasLeadIn = false;
      continue;
    }

    // Item definisi ber-lead-in bold berturut-turut (mis. "Kelayakan teknis. ...", "Proses 1.0 ... . ...")
    if (boldLeadInIndices.has(i)) {
      push("list");
      seenFirstBodyOrHeading = true;
      prevWasLeadIn = false;
      continue;
    }

    // Paragraf isi standar
    push("body");
    seenFirstBodyOrHeading = true;
    prevWasLeadIn = looksLikeListLeadIn(txt);
  }

  return blocks;
}
