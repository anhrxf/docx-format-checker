import JSZip from "jszip";
import { BIB_HEADING_RE } from "./docxClassifier";
import { inspectEditableParagraphs } from "./docxSurgicalEditor";
import {
  W_NS,
  findDirectChildren,
  getParagraphText,
} from "./ooxml";

export interface PlaceholderFinding {
  id: string;
  paragraphIndex: number | null;
  matchedText: string;
  snippet: string;
  category: "bracket-placeholder" | "template-note" | "dummy-token";
  deletable: boolean;
}

export interface MissingCitationItem {
  citation: string;
  author: string;
  year: string;
  paragraphIndex: number;
}

export interface UncitedReferenceItem {
  entrySnippet: string;
  author: string;
  year: string;
  paragraphIndex: number;
}

export interface AlphabeticalIssueItem {
  entrySnippet: string;
  expectedBefore: string;
  paragraphIndex: number;
}

export interface CitationAuditResult {
  hasBibliography: boolean;
  totalInTextCitations: number;
  totalBibliographyEntries: number;
  missingFromBibliography: MissingCitationItem[];
  uncitedInText: UncitedReferenceItem[];
  alphabeticalIssues: AlphabeticalIssueItem[];
}

const BRACKET_PLACEHOLDER_PATTERNS: RegExp[] = [
  /\[(?:sisipkan|masukkan|tempatkan|isi|tempel|ganti|lampirkan|contoh)[^\]]{2,140}\]/gi,
  /\[[^\]]{3,100}(?:di sini|here)[^\]]*\]/gi,
];

const TEMPLATE_NOTE_BODY_RE =
  /(?:opsional|wajib dihapus sebelum|klik kanan.*Update Field)/i;

const DUMMY_TOKEN_PATTERNS: RegExp[] = [
  /\bXX+[A-Z0-9]*XX+\b/g,
  /\b(?:NPM|NIM|NIDN|NIK)\s*[:.]?\s*(?:x{4,}|9{5,})\b/gi,
  /\b202X\b/g,
  /\bTeori\s+[AB]\b/g,
  /\bJudul\s+Teori\s+\d+\b/gi,
  /<JUDUL[^>]*>/gi,
];

function buildSnippet(text: string, maxLen = 110): string {
  const cleaned = text.replace(/\s+/g, " ").trim();
  return cleaned.length > maxLen ? `${cleaned.slice(0, maxLen - 1)}…` : cleaned;
}

function collectPlaceholderMatchesForText(
  text: string,
  paragraphIndex: number | null,
  deletable: boolean,
  sourcePrefix: string
): PlaceholderFinding[] {
  const trimmed = text.trim();
  if (!trimmed) return [];

  const found: PlaceholderFinding[] = [];
  const seenKey = new Set<string>();
  const snippet = buildSnippet(trimmed);

  const pushFinding = (
    category: PlaceholderFinding["category"],
    matchedText: string
  ) => {
    const cleanMatch = matchedText.trim();
    if (!cleanMatch) return;
    const dedupKey = `${category}|${cleanMatch.toLowerCase()}`;
    if (seenKey.has(dedupKey)) return;
    seenKey.add(dedupKey);
    found.push({
      id: `ph-${sourcePrefix}-${category}-${found.length}`,
      paragraphIndex,
      matchedText: cleanMatch,
      snippet,
      category,
      deletable,
    });
  };

  for (const re of BRACKET_PLACEHOLDER_PATTERNS) {
    re.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = re.exec(trimmed)) !== null) {
      pushFinding("bracket-placeholder", m[0]);
    }
  }

  if (/^Catatan\s*:/i.test(trimmed)) {
    pushFinding("template-note", buildSnippet(trimmed, 70));
  } else {
    const noteMatch = TEMPLATE_NOTE_BODY_RE.exec(trimmed);
    if (noteMatch) {
      pushFinding("template-note", noteMatch[0]);
    }
  }

  for (const re of DUMMY_TOKEN_PATTERNS) {
    re.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = re.exec(trimmed)) !== null) {
      pushFinding("dummy-token", m[0]);
    }
  }

  return found;
}

/**
 * Mendeteksi sisa teks panduan template, placeholder kurung siku, dan token identitas dummy.
 */
export async function detectTemplatePlaceholders(
  docxBlob: Blob
): Promise<PlaceholderFinding[]> {
  const metas = await inspectEditableParagraphs(docxBlob);
  const findings: PlaceholderFinding[] = [];

  for (const meta of metas) {
    if (!meta.text.trim()) continue;
    const items = collectPlaceholderMatchesForText(
      meta.text,
      meta.paragraphIndex,
      meta.deletable,
      `p${meta.paragraphIndex}`
    );
    findings.push(...items);
  }

  // Periksa tabel/kotak placeholder 1 baris di dalam <w:body>
  const zip = await JSZip.loadAsync(await docxBlob.arrayBuffer());
  const docFile = zip.file("word/document.xml");
  if (docFile) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(await docFile.async("text"), "application/xml");
    const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
    if (body) {
      const tables = findDirectChildren(body, "tbl");
      tables.forEach((tbl, tblIdx) => {
        const rows = findDirectChildren(tbl, "tr");
        if (rows.length !== 1) return;
        const rowText = findDirectChildren(rows[0], "tc")
          .map((tc) =>
            findDirectChildren(tc, "p")
              .map((p) => getParagraphText(p))
              .join(" ")
          )
          .join(" ")
          .replace(/\s+/g, " ")
          .trim();
        if (!rowText) return;
        const items = collectPlaceholderMatchesForText(
          rowText,
          null,
          false,
          `tbl${tblIdx}`
        );
        findings.push(...items);
      });
    }
  }

  return findings;
}

const STOP_AFTER_BIB_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|LAMPIRAN(?:\s+[A-Z0-9]+)?\b|APPENDIX(?:\s+[A-Z0-9]+)?\b|DOKUMENTASI\s*$)/i;

const FRONT_MATTER_ZONE_START_RE =
  /^(?:LEMBAR\s+(?:PENGESAHAN|PERSETUJUAN)|HALAMAN\s+(?:PENGESAHAN|PERSETUJUAN)|KATA\s+PENGANTAR|UCAPAN\s+TERIMA\s+KASIH|SURAT\s+PERNYATAAN|DAFTAR\s+ISI|DAFTAR\s+TABEL|DAFTAR\s+GAMBAR|DAFTAR\s+LAMPIRAN|TABLE\s+OF\s+CONTENTS)\s*:?\s*$/i;

const BODY_CHAPTER_START_RE =
  /^(?:BAB\s+[IVXLCDM0-9]+\b|\d+\.\d+\.?\s+\S|PENDAHULUAN|LATAR\s+BELAKANG|INTRODUCTION|ABSTRACT|ABSTRAK|SYSTEM\s+REQUEST)\b/i;

const NON_AUTHOR_PREFIX_RE =
  /^(?:Tabel|Table|Gambar|Figure|Fig\.?|Bab|Lampiran|Appendix|Persamaan|Equation|Eq\.?|Pasal|Ayat|Halaman|Hal\.?|Page|No\.?|Tahun|Pada|Sejak|Hingga|Sampai|Antara|Periode|Versi|Edisi|Januari|Februari|Maret|April|Mei|Juni|Juli|Agustus|September|Oktober|November|Desember|January|February|March|April|May|June|July|August|October|December)\b/i;

const MONTH_OR_NON_AUTHOR_TOKEN_RE =
  /^(?:januari|februari|maret|april|mei|juni|juli|agustus|september|oktober|november|desember|january|february|march|may|june|july|august|october|december|tabel|table|gambar|figure|bab|lampiran|appendix|tahun|halaman|pasal|ayat|persamaan|equation)$/i;

interface BibEntryParsed {
  paragraphIndex: number;
  entrySnippet: string;
  displayAuthor: string;
  year: string;
  sortKey: string;
  authorKeys: Set<string>;
}

function normalizeSortToken(raw: string): string {
  return raw
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/^the\s+/i, "")
    .replace(/[^a-z0-9\s-]/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function parseBibliographyEntry(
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

  // Pisahkan penulis pertama bila terdapat beberapa penulis
  const firstAuthorSegment = authorSection
    .split(/\s*(?:&|\bdan\b|\band\b|;)\s*/i)[0]
    .trim();
  const commaIdx = firstAuthorSegment.indexOf(",");
  const hasInvertedComma = commaIdx > 0;
  const leadingSurnameRaw = hasInvertedComma
    ? firstAuthorSegment.slice(0, commaIdx).trim()
    : firstAuthorSegment.replace(/\.$/, "").trim();

  const sortKey = normalizeSortToken(leadingSurnameRaw);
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
  const fullAuthorKey = normalizeSortToken(firstAuthorSegment);
  if (fullAuthorKey) authorKeys.add(fullAuthorKey);

  return {
    paragraphIndex,
    entrySnippet: buildSnippet(cleaned, 95),
    displayAuthor: leadingSurnameRaw,
    year,
    sortKey,
    authorKeys,
  };
}

function parseCitationAuthorKeys(authorRaw: string): {
  displayAuthor: string;
  keys: string[];
} | null {
  let segment = authorRaw
    .replace(/\b(?:et\s+al\.?|dkk\.?)\b/gi, "")
    .replace(/[.,;\s]+$/g, "")
    .trim();
  if (!segment || !/[A-Za-zÀ-ÖØ-öø-ÿ]{2,}/.test(segment)) return null;
  if (/^\d/.test(segment)) return null;
  if (NON_AUTHOR_PREFIX_RE.test(segment)) return null;

  const parts = segment.split(/\s*(?:&|\bdan\b|\band\b|\/)\s*/i);
  segment = parts[0].replace(/,.*$/, "").trim();
  if (!segment || MONTH_OR_NON_AUTHOR_TOKEN_RE.test(segment)) return null;

  const norm = normalizeSortToken(segment);
  if (!norm) return null;

  const keys = new Set<string>([norm]);
  const words = norm.split(/\s+/).filter(Boolean);
  if (words.length > 0) {
    keys.add(words[0]);
    if (words.length > 1) {
      keys.add(words[words.length - 1]);
    }
  }
  return { displayAuthor: segment, keys: Array.from(keys) };
}

function extractInTextCitationsFromParagraph(
  text: string,
  paragraphIndex: number
): Array<{
  citation: string;
  author: string;
  keys: string[];
  year: string;
  paragraphIndex: number;
}> {
  const results: Array<{
    citation: string;
    author: string;
    keys: string[];
    year: string;
    paragraphIndex: number;
  }> = [];
  const usedParenSpans: Array<{ start: number; end: number }> = [];

  // 1. Sitasi dalam kurung: (Laudon & Laudon, 2007), (Murod et al., 2024), (A, 2025; B, 2022)
  const parenRe = /\(([^()]{4,200})\)/g;
  let pm: RegExpExecArray | null;
  while ((pm = parenRe.exec(text)) !== null) {
    const inner = pm[1];
    const items = inner.split(/\s*;\s*/);
    let matchedParen = false;
    for (const rawItem of items) {
      const item = rawItem
        .trim()
        .replace(
          /^(?:lihat(?:\s+juga)?|baca|misalnya|contohnya|dalam|seperti(?:\s+dikutip\s+dalam)?|see(?:\s+also)?|cf\.|e\.g\.|i\.e\.)\s*,?\s*/i,
          ""
        )
        .replace(/,\s*(?:hal\.?|hlm\.?|pp?\.?)\s*\d+(?:\s*[-–]\s*\d+)?\s*$/i, "")
        .trim();

      const m =
        /^([A-Za-zÀ-ÖØ-öø-ÿ][A-Za-zÀ-ÖØ-öø-ÿ0-9.'’&/\-\s,]{1,95}?)\s*,\s*((?:19|20)\d{2}[a-z]?|n\.d\.|t\.t\.)$/i.exec(
          item
        );
      if (!m) continue;

      const parsedAuthor = parseCitationAuthorKeys(m[1]);
      if (!parsedAuthor) continue;

      matchedParen = true;
      results.push({
        citation: `(${rawItem.trim()})`,
        author: parsedAuthor.displayAuthor,
        keys: parsedAuthor.keys,
        year: m[2].toLowerCase(),
        paragraphIndex,
      });
    }
    if (matchedParen) {
      usedParenSpans.push({ start: pm.index, end: pm.index + pm[0].length });
    }
  }

  // 2. Sitasi naratif: Sommerville (2021), Christanto dan Somya (2023), Murod et al. (2024)
  const narrativeRe =
    /\b([A-ZÀ-Ö][A-Za-zÀ-ÖØ-öø-ÿ.'’\-]+(?:\s+(?:dan|and|&|et\s+al\.?|dkk\.?|van|der|de|[A-ZÀ-Ö][A-Za-zÀ-ÖØ-öø-ÿ.'’\-]+)){0,4})\s*\(\s*((?:19|20)\d{2}[a-z]?|n\.d\.|t\.t\.)(?:\s*,\s*(?:hal\.?|hlm\.?|pp?\.?)\s*\d+(?:\s*[-–]\s*\d+)?)?\s*\)/g;
  let nm: RegExpExecArray | null;
  while ((nm = narrativeRe.exec(text)) !== null) {
    const start = nm.index;
    const end = start + nm[0].length;
    if (usedParenSpans.some((s) => start >= s.start && end <= s.end)) continue;

    const parsedAuthor = parseCitationAuthorKeys(nm[1]);
    if (!parsedAuthor) continue;

    results.push({
      citation: nm[0].replace(/\s+/g, " ").trim(),
      author: parsedAuthor.displayAuthor,
      keys: parsedAuthor.keys,
      year: nm[2].toLowerCase(),
      paragraphIndex,
    });
  }

  return results;
}

/**
 * Mengaudit kesesuaian sitasi dalam teks dengan entri pada Daftar Pustaka (missing, uncited, dan urutan A–Z).
 */
export async function auditCitationsAndBibliography(
  docxBlob: Blob
): Promise<CitationAuditResult> {
  const metas = await inspectEditableParagraphs(docxBlob);

  // Cari heading Daftar Pustaka / References
  let bibHeadingIdx = -1;
  for (let i = 0; i < metas.length; i++) {
    const txt = metas[i].text.replace(/\s+/g, " ").trim();
    if (BIB_HEADING_RE.test(txt)) {
      bibHeadingIdx = i;
      break;
    }
  }

  const bibEntries: BibEntryParsed[] = [];
  if (bibHeadingIdx >= 0) {
    for (let i = bibHeadingIdx + 1; i < metas.length; i++) {
      const txt = metas[i].text.replace(/\s+/g, " ").trim();
      if (!txt) continue;
      if (STOP_AFTER_BIB_RE.test(txt)) break;
      const parsed = parseBibliographyEntry(txt, metas[i].paragraphIndex);
      if (parsed) bibEntries.push(parsed);
    }
  }

  // Kumpulkan sitasi pada badan teks sebelum Daftar Pustaka (abaikan Cover, Pengesahan, dan TOC)
  const bodyEndLimit = bibHeadingIdx >= 0 ? bibHeadingIdx : metas.length;
  let inFrontMatterOrToc = false;
  let passedCover = false;

  const inTextCitations: Array<{
    citation: string;
    author: string;
    keys: string[];
    year: string;
    paragraphIndex: number;
  }> = [];

  for (let i = 0; i < bodyEndLimit; i++) {
    const meta = metas[i];
    const txt = meta.text.replace(/\s+/g, " ").trim();
    if (!txt) continue;

    if (FRONT_MATTER_ZONE_START_RE.test(txt)) {
      inFrontMatterOrToc = true;
      passedCover = true;
      continue;
    }

    if (BODY_CHAPTER_START_RE.test(txt)) {
      inFrontMatterOrToc = false;
      passedCover = true;
    } else if (!passedCover && !inFrontMatterOrToc) {
      const looksLikeProseOrCitation =
        /[a-z].*[.!?]$/.test(txt) ||
        /\(\s*(?:19|20)\d{2}[a-z]?\s*\)|,\s*(?:19|20)\d{2}[a-z]?\s*\)/.test(txt) ||
        (txt.length > 140 && !/^(?:diajukan|disusun)\b/i.test(txt));
      if (looksLikeProseOrCitation) {
        passedCover = true;
      } else {
        continue;
      }
    }

    if (inFrontMatterOrToc) continue;
    // Abaikan baris TOC bertab nomor halaman
    if (/\t\s*(?:\d+|[ivxlcdm]+)\s*$/i.test(meta.text)) continue;

    inTextCitations.push(
      ...extractInTextCitationsFromParagraph(txt, meta.paragraphIndex)
    );
  }

  const matchedBibIndices = new Set<number>();
  const missingFromBibliography: MissingCitationItem[] = [];
  const seenMissingKey = new Set<string>();

  for (const cite of inTextCitations) {
    const matchedIdx = bibEntries.findIndex((entry) => {
      const sameYear =
        entry.year === cite.year ||
        entry.year.replace(/[a-z]$/, "") === cite.year.replace(/[a-z]$/, "");
      if (!sameYear) return false;
      return cite.keys.some((k) => entry.authorKeys.has(k));
    });

    if (matchedIdx >= 0) {
      matchedBibIndices.add(matchedIdx);
    } else {
      const missingKey = `${cite.keys[0]}|${cite.year}`;
      if (!seenMissingKey.has(missingKey)) {
        seenMissingKey.add(missingKey);
        missingFromBibliography.push({
          citation: cite.citation,
          author: cite.author,
          year: cite.year,
          paragraphIndex: cite.paragraphIndex,
        });
      }
    }
  }

  const uncitedInText: UncitedReferenceItem[] = [];
  for (let i = 0; i < bibEntries.length; i++) {
    if (!matchedBibIndices.has(i)) {
      uncitedInText.push({
        entrySnippet: bibEntries[i].entrySnippet,
        author: bibEntries[i].displayAuthor,
        year: bibEntries[i].year,
        paragraphIndex: bibEntries[i].paragraphIndex,
      });
    }
  }

  // Cek urutan alfabetis A–Z berdasarkan surname/key penulis pertama
  const alphabeticalIssues: AlphabeticalIssueItem[] = [];
  for (let i = 1; i < bibEntries.length; i++) {
    const curr = bibEntries[i];
    const outOfOrderPrev = bibEntries
      .slice(0, i)
      .find((prev) => prev.sortKey.localeCompare(curr.sortKey, "en") > 0);
    if (outOfOrderPrev) {
      alphabeticalIssues.push({
        entrySnippet: curr.entrySnippet,
        expectedBefore: outOfOrderPrev.entrySnippet,
        paragraphIndex: curr.paragraphIndex,
      });
    }
  }

  return {
    hasBibliography: bibHeadingIdx >= 0,
    totalInTextCitations: inTextCitations.length,
    totalBibliographyEntries: bibEntries.length,
    missingFromBibliography,
    uncitedInText,
    alphabeticalIssues,
  };
}
