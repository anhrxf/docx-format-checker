import { FormatRule } from "@/types/format";
import {
  ResolvedStyleContext,
  W_NS,
  findDirectChild,
  findDirectChildren,
  getActiveNumPrInfo,
  getParagraphText,
  getParagraphVisibleRuns,
  getRunText,
  getWAttr,
  hasExplicitPageBreak,
  hasParagraphDrawing,
  hasParagraphMath,
  hasParagraphExplicitBoldOff,
  hasParagraphSoftBreak,
  hasParagraphTab,
  isHiddenTocAnchor,
  isParagraphBold,
  resolveStyleProp,
} from "./ooxml";
import { DAFTAR_LAMPIRAN_ITEM_RE, isBabProseOutlineText } from "./docx/sharedHelpers";

export type BlockRole =
  | "cover"
  | "cover-table"
  | "layout-table"
  | "title-repeat"
  | "paper-header"
  | "abstract-heading"
  | "abstract-body"
  | "toc-heading"
  | "toc-entry"
  | "toc"
  | "hidden-anchor"
  | "pdf-page-artifact"
  | "h1"
  | "h2"
  | "h3"
  | "h4"
  | "h5"
  | "caption"
  | "caption-cont"
  | "apa-caption-title"
  | "apa-note"
  | "signature"
  | "bibliography"
  | "code"
  | "equation"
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

const BAB_ONLY_RE = /^BAB\s+[IVXLCDM0-9]+\s*$/i;

const TOP_LEVEL_ONLY_H1_RE =
  /^(BAB\s+[IVXLCDM0-9]+\b|KATA PENGANTAR|PRAKATA|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|UCAPAN TERIMA KASIH|INTISARI|DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR RUMUS|DAFTAR LAMPIRAN|TABLE OF CONTENTS|DOKUMENTASI|DAFTAR PUSTAKA(?:\s*[:.]?\s*$)|(?:REFERENCES|WORKS CITED|BIBLIOGRAPHY)(?:\s*[:.]?\s*$)|LAMPIRAN(?:\s+[A-Z0-9]+)?\b)/i;

const KNOWN_H1_RE =
  /^(BAB\s+[IVXLCDM0-9]+\b|KATA PENGANTAR|PRAKATA|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|UCAPAN TERIMA KASIH|MOTTO|PERSEMBAHAN|INTISARI|DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR RUMUS|DAFTAR LAMPIRAN|TABLE OF CONTENTS|DOKUMENTASI|DAFTAR PUSTAKA(?:\s*[:.]?\s*$)|(?:REFERENCES|WORKS CITED|BIBLIOGRAPHY)(?:\s*[:.]?\s*$)|LAMPIRAN(?:\s+[A-Z0-9]+)?\b|PENDAHULUAN|LATAR BELAKANG|TINJAUAN PUSTAKA|METODOLOGI(?:\s+PENELITIAN)?|HASIL DAN PEMBAHASAN|PEMBAHASAN|KESIMPULAN|PENUTUP|RINGKASAN EKSEKUTIF|SYSTEM REQUEST)/i;

const TOC_HEADING_RE =
  /^(DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR RUMUS|DAFTAR LAMPIRAN|TABLE OF CONTENTS)\b/i;

export const BIB_HEADING_RE =
  /^(?:(?:\d+|[IVX]+)\.?\s+)?(DAFTAR PUSTAKA|DAFTAR REFERENSI|REFERENSI|REFERENCES|WORKS CITED|BIBLIOGRAPHY)\s*:?\s*$/i;

function isCoverClosingLine(txt: string): boolean {
  const clean = txt.trim();
  if (!clean || clean.length > 90) return false;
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
  if (
    /^[A-Za-zÀ-ÿ][A-Za-zÀ-ÿ\s.-]{1,38},?\s*(?:19|20)\d{2}$/i.test(clean) &&
    !/^(?:bab|bagian|pasal|subbab|daftar|tabel|gambar)\b/i.test(clean)
  ) {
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

function hasInlinePageBreakBeforeText(p: Element): boolean {
  let sawText = false;
  let foundBreakBefore = false;
  const walk = (node: Element) => {
    if (foundBreakBefore || sawText) return;
    for (let i = 0; i < node.childNodes.length; i++) {
      const child = node.childNodes[i];
      if (child.nodeType !== 1) continue;
      const el = child as Element;
      const name = el.localName;
      if (name === "pPr" || name === "sectPr" || name === "rPr") continue;
      if (name === "br") {
        const brType = el.getAttribute("w:type") ?? el.getAttribute("type");
        if (brType === "page") {
          foundBreakBefore = true;
          return;
        }
      } else if (name === "t") {
        if ((el.textContent ?? "").trim().length > 0) {
          sawText = true;
          return;
        }
      } else {
        walk(el);
        if (foundBreakBefore || sawText) return;
      }
    }
  };
  walk(p);
  return foundBreakBefore;
}

const FRONT_MATTER_H1_RE =
  /^(KATA PENGANTAR|PRAKATA|INTISARI|ABSTRAK|ABSTRACT|(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN|PERNYATAAN(?:\s+\S+){0,6}|PERSEMBAHAN|MOTTO(?:\s+\S+){0,3})|(?:SURAT\s+)?PERNYATAAN(?:\s+KEASLIAN(?:\s+\S+){0,5})?|UCAPAN TERIMA KASIH|MOTTO|PERSEMBAHAN|DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR RUMUS|DAFTAR LAMPIRAN)\s*$/i;

const STANDALONE_ABSTRACT_RE = /^(ABSTRAK|ABSTRACT)\s*:?\s*$/i;
const INLINE_ABSTRACT_RE = /^(ABSTRAK|ABSTRACT|INDEX TERMS|KEYWORDS|KATA KUNCI)\s*[—:\-]/i;
const APA_NOTE_RE = /^Note\.\s+\S/i;

const ROMAN_H1_RE = /^(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)\.\s+[A-Z]/;
const NUMBERED_H1_RE = /^\d{1,2}\.?\s+[A-Z]/;
const DATE_LINE_RE =
  /^\d{1,2}\s+(jan|feb|mar|apr|may|mei|jun|jul|aug|agu|sep|oct|okt|nov|dec|des)[a-z]*\s+\d{4}\b/i;
const H4_TEXT_RE = /^\d+\.\d+\.\d+\.\d+\.?\s+\S/;
const H3_TEXT_RE = /^(?:\d+|[A-Z])\.\d+\.\d+\.?\s+\S/;
const H2_TEXT_RE = /^(?:\d+\.\d+\.?\s+[A-Z0-9(\[]|[A-Z]\.\d+\.?\s+\S)/;

export interface NumberingLevelSpec {
  lvlText: string;
  numFmt?: string;
  leftTwip?: number;
  hangingTwip?: number;
}

export function parseNumberingMap(
  numberingDoc?: Document | null
): Map<string, NumberingLevelSpec> {
  const numberingMap = new Map<string, NumberingLevelSpec>();
  if (!numberingDoc) return numberingMap;

  const readLevel = (lvl: Element): NumberingLevelSpec => {
    const pPr = findDirectChild(lvl, "pPr");
    const ind = pPr ? findDirectChild(pPr, "ind") : null;
    const left = getWAttr(ind, "left");
    const hanging = getWAttr(ind, "hanging");
    const numFmt = getWAttr(findDirectChild(lvl, "numFmt"), "val") ?? "";
    const spec: NumberingLevelSpec = {
      lvlText: getWAttr(findDirectChild(lvl, "lvlText"), "val") ?? "",
    };
    if (numFmt) {
      spec.numFmt = numFmt;
    }
    if (left !== null && Number.isFinite(Number(left))) {
      spec.leftTwip = Number(left);
    }
    if (hanging !== null && Number.isFinite(Number(hanging))) {
      spec.hangingTwip = Number(hanging);
    }
    return spec;
  };

  const abstractLevels = new Map<string, Map<number, NumberingLevelSpec>>();
  for (const abstractNum of Array.from(
    numberingDoc.getElementsByTagNameNS(W_NS, "abstractNum")
  )) {
    const abstractId = getWAttr(abstractNum, "abstractNumId");
    if (abstractId === null) continue;
    const levels = new Map<number, NumberingLevelSpec>();
    for (const lvl of findDirectChildren(abstractNum, "lvl")) {
      const ilvl = Number(getWAttr(lvl, "ilvl") ?? 0);
      if (Number.isInteger(ilvl) && ilvl >= 0) levels.set(ilvl, readLevel(lvl));
    }
    abstractLevels.set(abstractId, levels);
  }

  for (const num of Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "num"))) {
    const numId = getWAttr(num, "numId");
    const abstractId = getWAttr(findDirectChild(num, "abstractNumId"), "val");
    if (!numId || numId === "0" || !abstractId) continue;

    const levels = new Map(abstractLevels.get(abstractId) ?? []);
    for (const override of findDirectChildren(num, "lvlOverride")) {
      const ilvl = Number(getWAttr(override, "ilvl") ?? 0);
      if (!Number.isInteger(ilvl) || ilvl < 0) continue;
      const overrideLvl = findDirectChild(override, "lvl");
      if (!overrideLvl) continue;
      const base = levels.get(ilvl) ?? { lvlText: "" };
      const overrideSpec = readLevel(overrideLvl);
      levels.set(ilvl, {
        lvlText: overrideSpec.lvlText || base.lvlText,
        leftTwip: overrideSpec.leftTwip ?? base.leftTwip,
        hangingTwip: overrideSpec.hangingTwip ?? base.hangingTwip,
      });
    }

    for (const [ilvl, spec] of levels) {
      numberingMap.set(`${numId}:${ilvl}`, spec);
    }
  }

  return numberingMap;
}

function getCustomNumberedHeadingLevel(
  txt: string,
  numId: string,
  ilvl: number,
  pStyleVal: string,
  isBold: boolean,
  numberingMap: Map<string, NumberingLevelSpec>
): 0 | 1 | 2 | 3 | 4 {
  if (
    txt.length > 120 ||
    !isBold ||
    /^heading\s*[1-9]\b/i.test(pStyleVal) ||
    /\.$/.test(txt) && !/\b(?:No|Dr|Prof|St|Jr|Sr|vs|etc|dkk|dsb)\.$/i.test(txt)
  ) {
    return 0;
  }

  const lvlText = numberingMap.get(`${numId}:${ilvl}`)?.lvlText ?? "";
  if (/^BAB\s+%\d+/i.test(lvlText)) return 1;
  if (/(?:%\d+|\d+)\.(?:%\d+|\d+)\.(?:%\d+|\d+)\.(?:%\d+|\d+)/.test(lvlText)) {
    return 4;
  }
  if (/(?:%\d+|\d+)\.(?:%\d+|\d+)\.(?:%\d+|\d+)/.test(lvlText)) return 3;
  if (/(?:%\d+|\d+)\.(?:%\d+)/.test(lvlText)) return 2;
  return 0;
}

export const MONOSPACE_FONT_RE =
  /consolas|courier|menlo|monaco|fira\s*code|jetbrains\s*mono|lucida\s*console|dejavu\s*sans\s*mono|source\s*code/i;
const CODE_STYLE_RE = /code|source|listing|preformatted|verbatim/i;
const CODE_LINE_RE =
  /^(?:--|\/\/|\/\*|\*\/|[)}];?$|#\s|CREATE\s+(?:DATABASE|TABLE|TRIGGER|VIEW|INDEX)\b|DROP\b|USE\s+\w+\s*;|ALTER\s+TABLE\b|INSERT\s+INTO\b|UPDATE\s+\w+\s+SET\b|DELETE\s+FROM\b|SELECT\b|FROM\s+\w+|WHERE\b|(?:LEFT|RIGHT|INNER|OUTER)?\s*JOIN\b|GROUP\s+BY\b|ORDER\s+BY\b|HAVING\b|PRIMARY\s+KEY\b|FOREIGN\s+KEY\b|UNIQUE\s+KEY\b|CONSTRAINT\b|REFERENCES\s+\w+|BEGIN\s*$|END(?:\s+IF)?\s*(?:;|\/\/)?$|DECLARE\b|IF\s+[\w_.]+\s*[<>=]|ELSE\b|END\s+IF\b|CASE\b|WHEN\b|VALUES\s*\(|SIGNAL\s+SQLSTATE|START\s+TRANSACTION\s*;|COMMIT\s*;|ROLLBACK\s*;|DELIMITER\b|CHECK\s*\(|FOR\s+EACH\s+ROW\b)|[;{}]\s*$|\b(?:INT|TINYINT|BIGINT|VARCHAR|CHAR|DECIMAL|NUMERIC|DATE|DATETIME|TIMESTAMP|ENUM|BOOLEAN)\s*(?:\(|UNSIGNED|NOT\s+NULL|NULL)\b|\bENGINE\s*=|^\([^)]+\)\s*[,;]?$/i;

const STRICT_UNSHADED_CODE_LINE_RE =
  /^(?:--\s*(?:={2,}|-{2,}|\S)|\/\/\s*\S|\/\*|\*\/|[{}()\[\]];?\s*$|BEGIN\s*;?\s*$|END(?:\s+IF)?\s*;?\s*$|CREATE\s+(?:OR\s+REPLACE\s+)?(?:DATABASE|SCHEMA|TABLE|TRIGGER|VIEW|INDEX|PROCEDURE|FUNCTION)\b|DROP\s+(?:DATABASE|SCHEMA|TABLE|TRIGGER|VIEW|INDEX)\b|USE\s+[`"]?[a-z_][a-z0-9_]*[`"]?\s*;?\s*$|ALTER\s+TABLE\b|INSERT\s+INTO\b|UPDATE\s+[`"]?[a-z_][a-z0-9_]*[`"]?\s+SET\b|DELETE\s+FROM\b|SELECT\s+(?:\*|[a-z0-9_.,`"\s()*]+)\s+FROM\b|CONSTRAINT\s+[`"]?[a-z0-9_]+[`"]?\b|PRIMARY\s+KEY\s*\(|FOREIGN\s+KEY\s*\(|UNIQUE\s+KEY\b|VALUES\s*\(|SIGNAL\s+SQLSTATE\b|DELIMITER\b)|^[`"]?[a-z_][a-z0-9_]*[`"]?\s+(?:INT|TINYINT|BIGINT|SMALLINT|VARCHAR|CHAR|TEXT|DECIMAL|NUMERIC|DATETIME|TIMESTAMP|BOOLEAN|ENUM|FLOAT|DOUBLE)\s*(?:\(|NOT\s+NULL|UNSIGNED|AUTO_INCREMENT|PRIMARY\s+KEY|DEFAULT)|^(?:const|let|var|function|async\s+function|class|interface|type|import|export|def|public|private|protected)\s+[^\n.]{1,140}[;{:)]\s*$|^(?:if|else\s+if|for|while|switch|catch)\s*\([^)\n]+\)\s*\{\s*$|^}\s*(?:else|catch|finally)\b.*\{\s*$|^[`"\w$.\[\]]+\s*(?:=|:=|\+=|-=)\s*[^.!?\n]+;\s*$|^[a-z_][\w.]*\([^)\n]*\)\s*[;{]\s*$/i;

export function isStandaloneCodeOrSqlText(txt: string): boolean {
  const clean = txt.trim();
  if (!clean) return false;
  return STRICT_UNSHADED_CODE_LINE_RE.test(clean);
}

function getParagraphShadingFill(pPr: Element | null): string {
  if (!pPr) return "";
  const shd = findDirectChild(pPr, "shd");
  const fill = (getWAttr(shd, "fill") ?? "").toUpperCase();
  if (!fill || fill === "AUTO" || fill === "FFFFFF" || fill === "CLEAR") {
    return "";
  }
  return fill;
}

export function getParagraphDominantMonospaceFont(
  el: Element,
  pPr: Element | null,
  pStyleVal: string,
  styleCtx?: ResolvedStyleContext
): string | null {
  const pRPr = pPr ? findDirectChild(pPr, "rPr") : null;
  const pRFonts = pRPr ? findDirectChild(pRPr, "rFonts") : null;
  const pStyleFont = styleCtx ? resolveStyleProp(styleCtx, pStyleVal, "font") : undefined;
  const paraDefaultFont =
    getWAttr(pRFonts, "ascii") ??
    getWAttr(pRFonts, "hAnsi") ??
    getWAttr(pRFonts, "cs") ??
    pStyleFont ??
    "";

  const runs = getParagraphVisibleRuns(el).filter(
    (r) => getRunText(r).trim().length > 0
  );
  if (runs.length === 0) {
    return MONOSPACE_FONT_RE.test(paraDefaultFont) ? paraDefaultFont : null;
  }
  let monoChars = 0;
  let totalChars = 0;
  let firstMonoFont: string | null = null;
  for (const r of runs) {
    const t = getRunText(r).trim();
    const rPr = findDirectChild(r, "rPr");
    const rf = rPr ? findDirectChild(rPr, "rFonts") : null;
    const fontName =
      getWAttr(rf, "ascii") ??
      getWAttr(rf, "hAnsi") ??
      getWAttr(rf, "cs") ??
      paraDefaultFont;
    totalChars += t.length;
    if (MONOSPACE_FONT_RE.test(fontName)) {
      monoChars += t.length;
      if (!firstMonoFont) firstMonoFont = fontName;
    }
  }
  return totalChars > 0 && monoChars >= totalChars * 0.7 ? firstMonoFont : null;
}

function isCodeParagraph(
  el: Element,
  pPr: Element | null,
  pStyleVal: string,
  txt: string,
  styleCtx: ResolvedStyleContext,
  prevWasCode: boolean
): boolean {
  if (!txt) return false;
  if (CODE_STYLE_RE.test(pStyleVal)) return true;

  const isStructuralHeading =
    KNOWN_H1_RE.test(txt) ||
    H2_TEXT_RE.test(txt) ||
    H3_TEXT_RE.test(txt) ||
    H4_TEXT_RE.test(txt) ||
    isRealCaption(pStyleVal, txt);
  if (isStructuralHeading && !/^REFERENCES\s+\S+/i.test(txt)) {
    return false;
  }

  if (getParagraphDominantMonospaceFont(el, pPr, pStyleVal, styleCtx) !== null) {
    return true;
  }

  if (isStandaloneCodeOrSqlText(txt)) {
    return true;
  }

  const shdFill = getParagraphShadingFill(pPr);
  if (shdFill) {
    if (CODE_LINE_RE.test(txt)) return true;
    if (prevWasCode) return true;
  } else if (prevWasCode && CODE_LINE_RE.test(txt)) {
    return true;
  }
  return false;
}

function hasVisibleCellBorders(tbl: Element): boolean {
  const tcs = tbl.getElementsByTagNameNS(
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "tc"
  );
  for (let i = 0; i < tcs.length; i++) {
    const tcPr = findDirectChild(tcs[i], "tcPr");
    const tcb = tcPr ? findDirectChild(tcPr, "tcBorders") : null;
    if (!tcb) continue;
    for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"]) {
      const b = findDirectChild(tcb, side);
      const val = getWAttr(b, "val");
      if (val && val !== "none" && val !== "nil") return true;
    }
  }
  return false;
}

function isBorderlessLayoutTable(tbl: Element, compactOnly = false): boolean {
  const tblPr = findDirectChild(tbl, "tblPr");
  const borders = tblPr ? findDirectChild(tblPr, "tblBorders") : null;
  const rows = findDirectChildren(tbl, "tr");
  if (rows.length === 0) return false;
  if (hasVisibleCellBorders(tbl)) return false;

  if (borders) {
    const sides = ["top", "left", "bottom", "right", "insideH", "insideV"];
    const allNone = sides.every((s) => {
      const b = findDirectChild(borders, s);
      const val = getWAttr(b, "val");
      return !b || val === "none" || val === "nil";
    });
    if (allNone) {
      const firstRowTcs = findDirectChildren(rows[0], "tc");
      if (compactOnly && (rows.length > 6 || firstRowTcs.length > 3)) {
        return false;
      }
      const firstHdrShd = firstRowTcs.some((tc) => {
        const tcPr = findDirectChild(tc, "tcPr");
        const fill = (getWAttr(tcPr ? findDirectChild(tcPr, "shd") : null, "fill") ?? "").toUpperCase();
        return fill && fill !== "AUTO" && fill !== "FFFFFF" && fill !== "CLEAR";
      });
      if (!firstHdrShd) return true;
    }
  }
  return false;
}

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

const TOC_DOTS_RE = /(?:\.{3,}|(?:\.\s){3,})\s*(?:[ivxlcdm]+|\d{1,4})?\s*$/i;
const TOC_TAB_PAGE_RE = /\t\s*(?:[ivxlcdm]+|\d{1,4})\s*$/i;

const SIGNATURE_DATE_MONTH_RE =
  "(?:Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|January|February|March|April|May|June|July|August|September|October|November|December)";

const SIGNATURE_RE = new RegExp(
  `^(?:\\[[^\\]]+\\],\\s*(?:\\d{1,2}\\s+)?(?:${SIGNATURE_DATE_MONTH_RE}|\\w+)\\s+\\d{4}|[A-Z][a-z]+(?:\\s+[A-Z][a-z]+){0,2},\\s+(?:(?:\\d{1,2}\\s+)?${SIGNATURE_DATE_MONTH_RE}\\s+\\d{4}|(?:\\d{1,2}\\s+)?\\w+\\s+\\d{4}|\\[[^\\]]+\\])|(?:Mengetahui|Menyetujui|Disetujui(?:\\s+oleh)?|Diperiksa(?:\\s+oleh)?|Disahkan(?:\\s+oleh)?|Ketua(?:\\s+[A-Za-z .]+)?|Sekretaris|Bendahara|Dekan|Rektor|Kepala(?:\\s+[A-Za-z .]+)?|Koordinator|Pembimbing(?:\\s+[A-Za-z .]+)?|Dosen\\s+Pembimbing|Penguji(?:\\s+\\d+)?|Penulis|Penyusun|Mahasiswa|Hormat\\s+(?:kami|saya)|Yang\\s+membuat\\s+pernyataan)\\s*[,:]?)\\s*$`,
  "i"
);

function isCenteredAllCapsInstitutionTitle(txt: string, jcVal: string, hasSoftBreak: boolean): boolean {
  if (!txt || txt !== txt.toUpperCase() || !/[A-Z]{3,}/.test(txt)) return false;
  const looksLikeInstitutionOrDocTitle =
    hasSoftBreak ||
    /\b(?:SEKOLAH\s+TINGGI|UNIVERSITAS|INSTITUT|POLITEKNIK|FAKULTAS|PROGRAM\s+STUDI|YAYASAN|KEMENTERIAN|BUKU\s+INDUK|KEGIATAN\s+MAGANG)\b/.test(
      txt
    );
  return looksLikeInstitutionOrDocTitle && jcVal === "center";
}

const APPROVAL_H1_RE =
  /^(?:LEMBAR|HALAMAN)\s+(?:PENGESAHAN|PERSETUJUAN)\b/i;

export const TEMPLATE_NOTE_RE = /^Catatan\s*:/i;
export const TEMPLATE_PLACEHOLDER_RE = /^\[\s*sisipkan\b.*\]$/i;

export const MANUAL_LIST_RE =
  /^(\d{1,2}[.)]\s+\S|(?:i{1,3}|iv|vi{0,3}|ix|x|xi{0,2})[.)]\s+\S|[a-zA-Z][.)]\s+\S|[•●○▪▫]\s*\S|[-–—*]\s+\S)/;

const PERSON_INITIAL_NAME_RE =
  /^(?:[B-Z]\.\s+(?:[A-Z]\.\s+)*[A-Z][a-z]{1,20}(?:\s+(?:[A-Z][a-z]{1,20}|bin|binti|al-[A-Z][a-z]+)){0,4}(?:\s*,.*|\s*\d{5,})?|A\.\s+(?:[A-Z]\.\s+)*[A-Z][a-z]{1,20}(?:\s+[A-Z][a-z]{1,20}){1,4}(?:\s*,.*|\s*\d{5,}))$/;

export function isManualListText(txt: string): boolean {
  const clean = txt.trim();
  if (!MANUAL_LIST_RE.test(clean)) return false;
  if (PERSON_INITIAL_NAME_RE.test(clean)) return false;
  return true;
}

export const CAPTION_PROSE_VERBS_RE =
  /^(Tabel|Table|Gambar|Figure|Fig\.?)\s+([A-Z]\.?\d+|\d+(?:\.\d+)*|[IVX]+)\s+(menunjukkan|memetakan|merangkum|menjelaskan|menggambarkan|memperlihatkan|menyajikan|berikut|di\s+atas|di\s+bawah|adalah|berisi|memuat|merupakan|tersebut|ini|itu|shows|presents|illustrates|summarizes|depicts|displays|lists|below|above|is|are)\b/i;

export const CAPTION_PATTERN_RE =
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
): 0 | 1 | 2 | 3 | 4 | 5 {
  const m = pStyleVal.match(/^(?:heading|judul)\s*([1-5])$/i);
  if (m) return Number(m[1]) as 1 | 2 | 3 | 4 | 5;
  if (outlineLvl === "0") return 1;
  if (outlineLvl === "1") return 2;
  if (outlineLvl === "2") return 3;
  if (outlineLvl === "3") return 4;
  if (outlineLvl === "4") return 5;
  return 0;
}

function isTocLine(
  p: Element,
  pStyleVal: string,
  tabTxt: string,
  inTocBlock: boolean
): boolean {
  if (/^toc\d*$/i.test(pStyleVal) || /daftar\s*isi/i.test(pStyleVal)) return true;
  const fldSimples = p.getElementsByTagNameNS(W_NS, "fldSimple");
  for (let i = 0; i < fldSimples.length; i++) {
    const instr = getWAttr(fldSimples[i], "instr") ?? "";
    if (/\b(?:TOC|PAGEREF|HYPERLINK\s+\\l)\b/i.test(instr)) return true;
  }
  const instrs = p.getElementsByTagNameNS(
    "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "instrText"
  );
  for (let i = 0; i < instrs.length; i++) {
    if (/\bTOC\b/i.test(instrs[i].textContent ?? "")) return true;
  }
  if (TOC_DOTS_RE.test(tabTxt)) return true;
  const pPr = findDirectChild(p, "pPr");
  const hasTabsPr = Boolean(pPr && findDirectChild(pPr, "tabs"));
  if (
    inTocBlock &&
    tabTxt.length < 160 &&
    (hasParagraphTab(p) || hasTabsPr || tabTxt.includes("\t")) &&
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
    if (hasParagraphDrawing(el) || hasParagraphMath(el)) continue;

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
  if (idx >= runs.length || runBold(runs[idx]) || restText.length < 25) {
    return false;
  }

  // Jika lead-in diakhiri titik (bukan ":") dan diikuti paragraf naratif panjang/multi-kalimat,
  // perlakukan sebagai paragraf isi biasa (bukan bullet list) agar menjorok konsisten.
  if (!/:\s*$/.test(cleanLead) && (restText.length >= 150 || /\.\s+[A-Z]/.test(restText))) {
    return false;
  }

  return true;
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
      !isCoverClosingLine(txt) &&
      !hasNearbyClosingCoverSect(i)
    ) {
      return i;
    }

    // Halaman 2 APA / cover yang berakhir dengan pageBreakBefore pada judul ulang atau paragraf isi
    const hasPPrBreak = Boolean(pPr && findDirectChild(pPr, "pageBreakBefore"));
    if (
      nonEmptyCoverLines >= 2 &&
      hasExplicitPageBreak(el) &&
      !hasNearbyClosingCoverSect(i)
    ) {
      if (hasPPrBreak && !isCoverClosingLine(txt)) {
        return i;
      }
      if (hasInlinePageBreakBeforeText(el) && !isCoverClosingLine(txt)) {
        return i;
      }
      // Page break berada di akhir baris penutup cover (mis. "Tahun 2025" + Ctrl+Enter):
      // cover berakhir SETELAH paragraf ini, bukan sebelumnya.
      return i + 1;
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

function isDaftarLampiranIndexContinuation(
  bodyChildren: Element[],
  currIdx: number,
  currTxt: string,
  hasPageBreak: boolean,
  precededBySectionBreak: boolean
): boolean {
  if (hasPageBreak || precededBySectionBreak || !DAFTAR_LAMPIRAN_ITEM_RE.test(currTxt)) {
    return false;
  }
  for (let j = currIdx + 1; j < bodyChildren.length; j++) {
    const nextEl = bodyChildren[j];
    if (nextEl.localName === "tbl") {
      return false;
    }
    if (nextEl.localName !== "p") continue;
    const npPr = findDirectChild(nextEl, "pPr");
    const nextHasSect = Boolean(npPr && findDirectChild(npPr, "sectPr"));
    const nextHasPb =
      hasExplicitPageBreak(nextEl) ||
      Boolean(npPr && findDirectChild(npPr, "pageBreakBefore"));
    const nextTxt = getParagraphText(nextEl).trim();
    if (!nextTxt) {
      if (hasParagraphDrawing(nextEl) || hasParagraphMath(nextEl)) return false;
      if (nextHasSect || nextHasPb) return true;
      continue;
    }
    if (nextHasSect || nextHasPb) return true;
    if (DAFTAR_LAMPIRAN_ITEM_RE.test(nextTxt)) return true;
    if (
      TOC_HEADING_RE.test(nextTxt) ||
      BIB_HEADING_RE.test(nextTxt) ||
      FRONT_MATTER_H1_RE.test(nextTxt) ||
      /^BAB\s+[IVXLCDM0-9]+\b/i.test(nextTxt)
    ) {
      return true;
    }
    return false;
  }
  return true;
}

export function classifyDocumentBlocks(
  bodyChildren: Element[],
  rule: FormatRule,
  styleCtx: ResolvedStyleContext,
  bulletNumKeys: Set<string> = new Set(),
  numberingDoc?: Document | null
): ClassifiedBlock[] {
  const numberingMap = parseNumberingMap(numberingDoc);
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
  let inApprovalPage = false;
  let inSistematikaBlock = false;
  let inDaftarLampiranBlock = false;
  let inTocBlock = false;
  let inMainBody = false;
  let inAbstractBlock = false;
  let inPaperHeader = rule.hasCoverPage === false;
  let prevWasBabOnly = false;
  let prevWasLeadIn = false;
  let prevWasSectionBreak = false;
  let prevWasCode = false;
  let seenFirstBodyOrHeading = false;
  let protectedEmptyStreak = 0;

  for (let i = 0; i < bodyChildren.length; i++) {
    const el = bodyChildren[i];
    const currSect = sectionIndex;
    const precededBySectionBreak = prevWasSectionBreak;

    if (el.localName === "tbl") {
      let prevNonEmptyRole: BlockRole | undefined;
      for (let k = blocks.length - 1; k >= 0; k--) {
        const r = blocks[k].role;
        if (r !== "empty" && r !== "protected-empty" && r !== "hidden-anchor") {
          prevNonEmptyRole = r;
          break;
        }
      }
      const isPrecededByTableCaption =
        prevNonEmptyRole === "caption" ||
        prevNonEmptyRole === "caption-cont" ||
        prevNonEmptyRole === "apa-caption-title";
      const role: BlockRole =
        i < coverEndIdx
          ? "cover-table"
          : !isPrecededByTableCaption && isBorderlessLayoutTable(el, !inFrontMatter)
          ? "layout-table"
          : "table";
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
      prevWasCode = false;
      inPaperHeader = false;
      inSistematikaBlock = false;
      inDaftarLampiranBlock = false;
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
    const hasMath = hasParagraphMath(el);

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
      const isInvisibleAfterBreak =
        role === "empty" ||
        role === "hidden-anchor" ||
        (role === "protected-empty" && !hasMath && !hasDrawing);
      prevWasSectionBreak = hasSect
        ? true
        : isInvisibleAfterBreak
          ? prevWasSectionBreak
          : false;
    };

    if (txt && isHiddenTocAnchor(el, txt)) {
      push("hidden-anchor");
      continue;
    }

    // Halaman Cover
    if (i < coverEndIdx) {
      if (!txt) {
        if (hasMath) {
          push("protected-empty");
        } else if (hasSect || hasDrawing || hasPageBreak) {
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

    // Paragraf kosong / media-only / persamaan tanpa teks Word
    if (!txt) {
      if (hasMath) {
        protectedEmptyStreak = 0;
        push("protected-empty");
      } else if (hasDrawing) {
        protectedEmptyStreak = 0;
        inDaftarLampiranBlock = false;
        push("media");
      } else if (
        hasSect ||
        hasPageBreak ||
        ((inApprovalPage || (inFrontMatter && jcVal === "right")) &&
          protectedEmptyStreak < 5)
      ) {
        if (hasSect || hasPageBreak) {
          protectedEmptyStreak = 0;
          inTocBlock = false;
          inSistematikaBlock = false;
          inDaftarLampiranBlock = false;
          if (hasSect) inApprovalPage = false;
        } else {
          protectedEmptyStreak++;
        }
        push("protected-empty");
      } else {
        protectedEmptyStreak = 0;
        push("empty");
      }
      continue;
    }
    protectedEmptyStreak = 0;

    // Persamaan matematika (<m:oMathPara> atau <m:oMath> bernomor/pendek)
    if (
      hasMath &&
      (el.getElementsByTagNameNS(
        "http://schemas.openxmlformats.org/officeDocument/2006/math",
        "oMathPara"
      ).length > 0 ||
        (txt.length <= 24 && !/[A-Za-z]{4,}/.test(txt)) ||
        /^\s*\(?(?:persamaan|equation|eq\.?)?\s*[\d.]+\)?\s*$/i.test(txt))
    ) {
      push("equation");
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

    // Halaman Lembar Pengesahan / Persetujuan: jaga SEBELUM deteksi TOC agar nama/NIM (mis. \t2428240158)
    // tidak pernah diklasifikasikan sebagai "toc-entry" atau terpecah menjadi Heading1 baru.
    if (inApprovalPage) {
      const explicitLvlApproval = getExplicitHeadingLevel(pStyleVal, outlineLvl);
      const inheritedBoldApproval =
        resolveStyleProp(styleCtx, pStyleVal, "bold") ?? false;
      const isBoldApproval = isParagraphBold(el, inheritedBoldApproval);
      const exitsApproval =
        TOP_LEVEL_ONLY_H1_RE.test(txt) ||
        KNOWN_H1_RE.test(txt) ||
        STANDALONE_ABSTRACT_RE.test(txt) ||
        (explicitLvlApproval === 1 &&
          !APPROVAL_H1_RE.test(txt) &&
          jcVal !== "center") ||
        (txt.length > 160 && jcVal !== "center" && !isBoldApproval);
      if (!exitsApproval) {
        push("signature");
        prevWasBabOnly = false;
        prevWasLeadIn = false;
        continue;
      }
      inApprovalPage = false;
    }

    // TOC line check
    const tocEntryLines = getParagraphText(el, {
      preserveTab: true,
      preserveBr: true,
    });
    const tocLinesArr = tocEntryLines.split(/[\r\n\u2028]+/);
    if (
      !inMainBody &&
      !inApprovalPage &&
      (inTocBlock || inFrontMatter) &&
      (tocLinesArr.some((line) => /\t\s*(?:\d{1,4}|[ivxlcdm]+)\s*$/i.test(line.trim())) ||
        tocLinesArr
          .map((line) => line.trim())
          .filter((line) =>
            /^(?:Tabel\s+\d+(?:\.\d+)*|Gambar\s+\d+(?:\.\d+)*|BAB\s+[IVXLCDM0-9]+|(?:\d+(?:\.\d+)*)\b)/i.test(
              line
            )
          ).length >= 2)
    ) {
      push("toc-entry");
      inPaperHeader = false;
      prevWasCode = false;
      prevWasLeadIn = false;
      continue;
    }
    if (!inApprovalPage && isTocLine(el, pStyleVal, tabText, inTocBlock)) {
      push("toc");
      inPaperHeader = false;
      prevWasCode = false;
      continue;
    }
    if (inTocBlock) {
      inTocBlock = false;
    }

    // Jika sedang di TOC block, cek apakah sudah masuk bab berikutnya
    const explicitLvl = getExplicitHeadingLevel(pStyleVal, outlineLvl);
    const numInfo = getActiveNumPrInfo(pPr);
    const hasStyleNumPr =
      numInfo === null &&
      explicitLvl === 0 &&
      Boolean(resolveStyleProp(styleCtx, pStyleVal, "hasNumPr"));
    const hasEffectiveNumPr = numInfo !== null || hasStyleNumPr;
    const isBulletNum =
      numInfo !== null && bulletNumKeys.has(`${numInfo.numId}:${numInfo.ilvl}`);
    const inheritedBold = resolveStyleProp(styleCtx, pStyleVal, "bold") ?? false;
    const isBold = isParagraphBold(el, inheritedBold);
    const explicitBoldOff = hasParagraphExplicitBoldOff(el);
    const isCode = isCodeParagraph(el, pPr, pStyleVal, txt, styleCtx, prevWasCode);
    const customNumberedHeadingLvl =
      !inApprovalPage &&
      !isCode &&
      !isBabProseOutlineText(txt) &&
      numInfo !== null &&
      !isBulletNum
        ? getCustomNumberedHeadingLevel(
            txt,
            numInfo.numId,
            numInfo.ilvl,
            pStyleVal,
            isBold,
            numberingMap
          )
        : 0;

    if (inDaftarLampiranBlock) {
      if (
        isDaftarLampiranIndexContinuation(
          bodyChildren,
          i,
          txt,
          hasPageBreak,
          precededBySectionBreak
        )
      ) {
        push(hasEffectiveNumPr ? "list" : "toc-entry");
        inPaperHeader = false;
        prevWasBabOnly = false;
        prevWasLeadIn = false;
        continue;
      }
      inDaftarLampiranBlock = false;
    }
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
        customNumberedHeadingLvl > 0 ||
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
        customNumberedHeadingLvl > 0 ||
        KNOWN_H1_RE.test(txt) ||
        ROMAN_H1_RE.test(txt) ||
        (NUMBERED_H1_RE.test(txt) && txt.length < 90 && !/[.?]$/.test(txt));
      if (!isNextHeading && !hasSect && !hasEffectiveNumPr) {
        push("abstract-body");
        continue;
      }
      inAbstractBlock = false;
    }

    // Standalone Abstract / Keywords di tengah front-matter atau setelah section break
    if (INLINE_ABSTRACT_RE.test(txt) && txt.length > 25) {
      push("abstract-body");
      prevWasCode = false;
      continue;
    }

    // Blok Kode / Skrip SQL (harus dicek sebelum Daftar Pustaka dan Heading agar "REFERENCES tabel" tidak dianggap bab)
    if (isCode) {
      push("code");
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      prevWasCode = true;
      inBibliography = false;
      seenFirstBodyOrHeading = true;
      continue;
    }
    prevWasCode = false;

    // Daftar Pustaka: jangan pernah keluar ke Heading1 hanya karena sub-label ALL-CAPS (mis. PUSTAKA BUKU),
    // paragraph ber-style Reference/ListParagraph, atau penomoran internal sebelum LAMPIRAN/BAB.
    if (inBibliography) {
      if (TEMPLATE_NOTE_RE.test(txt)) {
        push("body");
        prevWasBabOnly = false;
        prevWasLeadIn = false;
        continue;
      }
      const isRefStyle = /^(?:reference|bibliography|daftar\s*pustaka)/i.test(
        pStyleVal
      );
      const isPostBibMajorSection =
        /^LAMPIRAN(?:\s+(?:[IVXLCDM]+|[A-Z]|\d+))?\b/i.test(txt) ||
        /^APPENDIX(?:\s+(?:[A-Z]|\d+))?\b/i.test(txt) ||
        /^BAB\s+[IVXLCDM0-9]+\b/i.test(txt) ||
        /^(?:BIOGRAFI\s+PENULIS|RIWAYAT\s+HIDUP|GLOSARIUM|INDEKS)\s*:?\s*$/i.test(
          txt
        );
      const exitsBib =
        !isRefStyle &&
        (isPostBibMajorSection ||
          (explicitLvl === 1 &&
            KNOWN_H1_RE.test(txt) &&
            !BIB_HEADING_RE.test(txt)) ||
          isRealCaption(pStyleVal, txt));
      if (!exitsBib) {
        push("bibliography");
        continue;
      }
      inBibliography = false;
    }

    // Blok tanda tangan rata kanan di akhir Kata Pengantar / Surat Pernyataan
    if (
      inFrontMatter &&
      !KNOWN_H1_RE.test(txt) &&
      !TEMPLATE_NOTE_RE.test(txt) &&
      (SIGNATURE_RE.test(txt) ||
        (jcVal === "right" && txt.length < 120 && explicitLvl === 0))
    ) {
      push("signature");
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      continue;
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
    let prevNonEmptyBlock = prevBlock;
    for (let k = blocks.length - 1; k >= 0; k--) {
      const r = blocks[k].role;
      if (r !== "empty" && r !== "protected-empty" && r !== "hidden-anchor") {
        prevNonEmptyBlock = blocks[k];
        break;
      }
    }

    const useApaCaption = rule.captionStyle === "apa" || rule.id === "apa-standar";
    if (
      useApaCaption &&
      prevNonEmptyBlock &&
      prevNonEmptyBlock.role === "caption" &&
      /^(?:Table|Figure|Fig\.?)\s+(?:\d+|[A-Z]\.?\d+)\s*$/i.test(prevNonEmptyBlock.text) &&
      txt.length > 0 &&
      txt.length < 220 &&
      explicitLvl === 0 &&
      !APA_NOTE_RE.test(txt) &&
      !CAPTION_PATTERN_RE.test(txt) &&
      !KNOWN_H1_RE.test(txt)
    ) {
      push("apa-caption-title");
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      continue;
    }

    if (
      useApaCaption &&
      APA_NOTE_RE.test(txt) &&
      prevNonEmptyBlock &&
      (prevNonEmptyBlock.role === "table" ||
        prevNonEmptyBlock.role === "layout-table" ||
        prevNonEmptyBlock.role === "media" ||
        prevNonEmptyBlock.role === "caption" ||
        prevNonEmptyBlock.role === "apa-caption-title" ||
        prevNonEmptyBlock.role === "apa-note")
    ) {
      push("apa-note");
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      continue;
    }

    if (
      prevBlock &&
      prevBlock.role === "caption" &&
      !/[.!?)]$/.test(prevBlock.text) &&
      (/\b(CV|PT|UD|dan|atau|di|pada|untuk|dari|yang|dengan|oleh|ke|serta|berdasarkan|tentang|dalam|melalui|sebagai)$/i.test(
        prevBlock.text
      ) ||
        /[,(\-–—]$/.test(prevBlock.text)) &&
      txt.length < 75 &&
      !/[.!?:]$/.test(txt) &&
      !/^[A-Za-z0-9_ ()/.-]{1,35}:\s+\S/.test(txt) &&
      !/\bsebagai berikut\.?$/i.test(txt) &&
      !isManualListText(txt) &&
      !hasEffectiveNumPr &&
      !H2_TEXT_RE.test(txt) &&
      !H3_TEXT_RE.test(txt) &&
      !KNOWN_H1_RE.test(txt) &&
      !isAllCapsHeadingCandidate(txt)
    ) {
      push("caption-cont");
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      continue;
    }

    // Bullet simbolik atau list bawaan Word (<w:numPr> / ListParagraph) tidak boleh dianggap Body atau Heading palsu
    const isBulletSymbol = /^([•●○▪▫]\s*\S|[-–—*]\s+\S)/.test(txt);
    const isBabProse = isBabProseOutlineText(txt);
    const isLongSentenceForNumPr =
      txt.length > 130 ||
      isBabProse ||
      (/[.!?]$/.test(txt) && txt.split(/\s+/).length > 10 && !KNOWN_H1_RE.test(txt));
    const looksLikeGenuineNumberedHeading =
      customNumberedHeadingLvl > 0 ||
      (!isBulletSymbol &&
        !isBulletNum &&
        !isBabProse &&
        (KNOWN_H1_RE.test(txt) ||
          ROMAN_H1_RE.test(txt) ||
          H2_TEXT_RE.test(txt) ||
          H3_TEXT_RE.test(txt) ||
          H4_TEXT_RE.test(txt) ||
          STANDALONE_ABSTRACT_RE.test(txt) ||
          (explicitLvl >= 1 &&
            !/list/i.test(pStyleVal) &&
            isBold &&
            !isLongSentenceForNumPr &&
            !/[.!?]$/.test(txt))));
    const isListAnnotatedHeading =
      explicitLvl >= 1 && (isBulletSymbol || isBulletNum || /list/i.test(pStyleVal));
    const isNativeList =
      (hasEffectiveNumPr && !looksLikeGenuineNumberedHeading) ||
      (explicitLvl === 0 && /list/i.test(pStyleVal));
    if (
      isListAnnotatedHeading ||
      (isNativeList && customNumberedHeadingLvl === 0) ||
      isBulletSymbol
    ) {
      push("list");
      seenFirstBodyOrHeading = true;
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      inTocBlock = false;
      continue;
    }

    if (customNumberedHeadingLvl > 0) {
      push(`h${customNumberedHeadingLvl}` as BlockRole);
      seenFirstBodyOrHeading = true;
      prevWasBabOnly = false;
      prevWasLeadIn = false;
      inTocBlock = false;
      continue;
    }

    // Deteksi Heading 1-5: prioritaskan struktur penomoran & judul bab nyata daripada pStyle kotor hasil konversi PDF
    let hLvl: 0 | 1 | 2 | 3 | 4 | 5 = 0;
    let nextNonEmptyTxt = "";
    if (
      explicitLvl !== 1 &&
      !hasPageBreak &&
      /^BAB\s+(?:\d+|[IVX]+)\b/i.test(txt)
    ) {
      for (let j = i + 1; j < Math.min(bodyChildren.length, i + 4); j++) {
        if (bodyChildren[j].localName === "p") {
          const nt = getParagraphText(bodyChildren[j]);
          if (nt) {
            nextNonEmptyTxt = nt;
            break;
          }
        } else if (bodyChildren[j].localName === "tbl") {
          break;
        }
      }
    }
    const looksLikeOutlineNextProse =
      /^(?:Pada\s+bab|Bab\s+(?:ini|pertama|kedua|ketiga|keempat|kelima|keenam|\d+|[IVXLCDM]+)|Berisi|Menguraikan|Menjelaskan)\b/i.test(
        nextNonEmptyTxt
      );
    const isBabOutlineInSistematika =
      inSistematikaBlock &&
      explicitLvl !== 1 &&
      !hasPageBreak &&
      /^BAB\s+(?:\d+|[IVXLCDM]+)\b/i.test(txt) &&
      looksLikeOutlineNextProse &&
      !BAB_ONLY_RE.test(txt);
    const isStandaloneBabOrChapterTitle =
      !isBabProse &&
      !isBabOutlineInSistematika &&
      (BAB_ONLY_RE.test(txt) ||
        (TOP_LEVEL_ONLY_H1_RE.test(txt) && !/\.\s*$/.test(txt)) ||
        (nextNonEmptyTxt.length > 0 &&
          nextNonEmptyTxt.length <= 65 &&
          nextNonEmptyTxt === nextNonEmptyTxt.toUpperCase() &&
          /[A-Z]{3,}/.test(nextNonEmptyTxt)));
    const isSistematikaOutline =
      isBabProse ||
      isBabOutlineInSistematika ||
      (explicitLvl !== 1 &&
        !hasPageBreak &&
        !TOC_HEADING_RE.test(txt) &&
        !BIB_HEADING_RE.test(txt) &&
        !H2_TEXT_RE.test(txt) &&
        !H3_TEXT_RE.test(txt) &&
        !H4_TEXT_RE.test(txt) &&
        !isStandaloneBabOrChapterTitle &&
        seenFirstBodyOrHeading &&
        /^BAB\s+(?:\d+|[IVXLCDM]+)\b/i.test(txt) &&
        /^Bab\s+(?:ini|pertama|kedua|ketiga|keempat|kelima|keenam|\d+|[IVXLCDM]+)\b/i.test(
          nextNonEmptyTxt
        ));

    const isLongSentence =
      txt.length > 130 ||
      (/[.!?]$/.test(txt) && txt.split(/\s+/).length > 10 && !KNOWN_H1_RE.test(txt));
    const isBoldOffPollutedHeading =
      explicitLvl >= 2 && explicitBoldOff && txt.length > 70;

    if (!isLongSentence && !isBoldOffPollutedHeading && !isSistematikaOutline) {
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
        (explicitLvl < 2 || TOP_LEVEL_ONLY_H1_RE.test(txt)) &&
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
        (useApaCaption || Boolean(rule.headings.h3Italic)) &&
        explicitLvl === 0 &&
        isBold &&
        jcVal === "left" &&
        txt.length < 70 &&
        !/[.:?!]$/.test(txt)
      ) {
        // APA Level 2 heading (rata kiri, bold, Title Case seperti "Results and Discussion")
        hLvl = 2;
      } else if (
        explicitLvl < 2 &&
        isAllCapsHeadingCandidate(txt) &&
        !prevWasLeadIn &&
        (explicitLvl === 1 ||
          ((isBold || jcVal === "center" || /\s/.test(txt)) &&
            (isBold || jcVal === "center" || seenFirstBodyOrHeading || i === coverEndIdx)))
      ) {
        hLvl = 1;
      } else if (
        explicitLvl < 2 &&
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
      if (/^(BAB\s+[IVXLCDM0-9]+\b|PENDAHULUAN)\b/i.test(txt)) {
        inMainBody = true;
        inFrontMatter = false;
      }
      inTocBlock = TOC_HEADING_RE.test(txt);
      inDaftarLampiranBlock = /^DAFTAR\s+LAMPIRAN\b/i.test(txt);
      inBibliography = BIB_HEADING_RE.test(txt);
      inFrontMatter = FRONT_MATTER_H1_RE.test(txt);
      inApprovalPage = APPROVAL_H1_RE.test(txt);
      inAbstractBlock =
        STANDALONE_ABSTRACT_RE.test(txt) &&
        (Boolean(rule.abstractNoIndent) ||
          rule.id === "apa-standar" ||
          rule.id === "mla-standar" ||
          rule.id === "chicago-turabian");
      inSistematikaBlock = false;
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

    if (hLvl === 2 || hLvl === 3 || hLvl === 4 || hLvl === 5) {
      inSistematikaBlock = /sistematika\s+penulisan/i.test(txt);
      inDaftarLampiranBlock = false;
      seenFirstBodyOrHeading = true;
      prevWasLeadIn = false;
      push(`h${hLvl}` as BlockRole);
      continue;
    }

    // Blok tanda tangan di Kata Pengantar (abaikan judul instansi ALL-CAPS ber-align center)
    if (
      inFrontMatter &&
      !isCenteredAllCapsInstitutionTitle(txt, jcVal, hasSoftBreak) &&
      SIGNATURE_RE.test(txt)
    ) {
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

export const STOP_AFTER_BIB_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|LAMPIRAN(?:\s+[A-Z0-9]+)?\b|APPENDIX(?:\s+[A-Z0-9]+)?\b|DOKUMENTASI\s*$)/i;

export interface BibEntryParsed {
  paragraphIndex: number;
  entrySnippet: string;
  displayAuthor: string;
  year: string;
  sortKey: string;
  authorKeys: Set<string>;
}

export function buildQualitySnippet(text: string, maxLen = 110): string {
  const cleaned = text.replace(/\s+/g, " ").trim();
  return cleaned.length > maxLen ? `${cleaned.slice(0, maxLen - 1)}…` : cleaned;
}

export function normalizeBibSortToken(raw: string): string {
  return raw
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/^the\s+/i, "")
    .replace(/[^a-z0-9\s-]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

export function parseBibliographyEntry(
  rawText: string,
  paragraphIndex: number
): BibEntryParsed | null {
  const cleaned = rawText
    .replace(/\s+/g, " ")
    .trim()
    .replace(/^\[\d+\]\s*/, "");
  if (!cleaned || cleaned.length < 10) return null;
  // Abaikan catatan template di dalam Daftar Pustaka
  if (/^(?:Catatan\s*:|\[)/i.test(cleaned)) return null;

  const yearMatch =
    /\(\s*((?:19|20)\d{2}[a-z]?|n\.d\.|t\.t\.)\s*\)/i.exec(cleaned) ??
    /,\s*((?:19|20)\d{2}[a-z]?)\s*\./.exec(cleaned);
  if (!yearMatch) return null;

  const year = yearMatch[1].toLowerCase();
  const authorSection = cleaned
    .slice(0, yearMatch.index)
    .replace(/[.,;:\s]+$/, "")
    .trim();
  if (!authorSection || !/[A-Za-z]{2,}/.test(authorSection)) return null;

  const firstAuthorSegment = authorSection
    .split(/\s*(?:&|\bdan\b|\band\b|;)\s*/i)[0]
    .trim();
  const commaIdx = firstAuthorSegment.indexOf(",");
  const hasInvertedComma = commaIdx > 0;
  const leadingSurnameRaw = hasInvertedComma
    ? firstAuthorSegment.slice(0, commaIdx).trim()
    : firstAuthorSegment.replace(/\.$/, "").trim();

  const sortKey = normalizeBibSortToken(leadingSurnameRaw);
  if (!sortKey) return null;

  const authorKeys = new Set<string>();
  authorKeys.add(sortKey);
  const sortWords = sortKey.split(/\s+/).filter(Boolean);
  if (sortWords.length > 0) {
    authorKeys.add(sortWords[0]);
    if (!hasInvertedComma && sortWords.length > 1) {
      authorKeys.add(sortWords[sortWords.length - 1]);
    }
  }
  const fullAuthorKey = normalizeBibSortToken(firstAuthorSegment);
  if (fullAuthorKey) authorKeys.add(fullAuthorKey);

  return {
    paragraphIndex,
    entrySnippet: buildQualitySnippet(cleaned, 95),
    displayAuthor: leadingSurnameRaw,
    year,
    sortKey,
    authorKeys,
  };
}
