import fs from "node:fs";
import path from "node:path";
import { NextResponse } from "next/server";
import {
  sanitizeRawAiDocumentMap,
  sanitizeRawAiResponse,
  type AiActiveRulesSummary,
  type AiDocumentMap,
  type AiParagraphInput,
} from "@/lib/aiAnalyzerTypes";

export const maxDuration = 60;

const MAX_PARAGRAPHS = 95;
const MAX_OUTLINE_PARAGRAPHS = 180;
const MAX_TOTAL_CHARS = 26_000;
const MAX_PARAGRAPH_CHARS = 2_000;
const MAX_RAW_BODY_BYTES = 250_000;
const RATE_LIMIT_WINDOW_MS = 60_000;
const RATE_LIMIT_MAX_REQUESTS = 45;

const ipRequestLog = new Map<string, number[]>();

const PASS1_SYSTEM_INSTRUCTION = `You are a senior Indonesian academic & international manuscript structural architect (PUEBI / EYD V + APA/IEEE/Kampus layout expert).

Your task in PASS 1 is to inspect a compact structural outline of an ENTIRE manuscript ("outline" array with index, text, localRole, styleId, isBold, isCentered, prevHasPageBreak, hasSectPr, isLandscape) along with "activeRules", and return a clean global Document Map JSON.

Rules for Document Map JSON:
1. "documentLanguage": "id" (Indonesian or Indonesian with foreign technical terms), "en" (predominantly English manuscript), or "mixed".
2. "coverRange": [startIndex, endIndex] or null.
   - MUST start from the first title/cover line and end on the VERY LAST trailing cover line (including institution, faculty, study program, city, and year such as "Tahun 2025", "2025", "Yogyakarta") immediately BEFORE front matter (LEMBAR PENGESAHAN / PERNYATAAN / KATA PENGANTAR / ABSTRAK / DAFTAR ISI).
   - Never exclude trailing cover institution/city/year lines from coverRange.
3. "frontMatterRange": [startIndex, endIndex] or null.
   - Spans from the first front-matter page after cover through the end of front matter right BEFORE main body (BAB I / Chapter I).
4. "tocRange": [startIndex, endIndex] or null.
   - Covers DAFTAR ISI, DAFTAR TABEL, DAFTAR GAMBAR, DAFTAR LAMPIRAN and their table-of-contents lines.
5. "bab1StartIndex": exact integer index where main body starts (BAB I / BAB 1 / Chapter 1 / 1. Introduction), or null.
6. "bibliographyHeadingIndex": exact integer index of standalone "DAFTAR PUSTAKA" / "REFERENSI" / "BIBLIOGRAPHY" heading, or null.
7. "appendixHeadingIndex": exact integer index of standalone "LAMPIRAN" / "APPENDIX" heading, or null.
8. "chapterIndices": sorted array of all major section / chapter heading indices (ABSTRAK, INTISARI, DAFTAR ISI, BAB I..V, DAFTAR PUSTAKA, LAMPIRAN).
9. "detectedProperNouns": ALL company/organization/institution/hospital/agency names, software/product/brand names, personal names, and ALL-CAPS acronyms discovered across the outline. These MUST NEVER be italicized.`;

const PASS1_RESPONSE_SCHEMA = {
  type: "OBJECT",
  required: [
    "documentLanguage",
    "coverRange",
    "frontMatterRange",
    "tocRange",
    "bab1StartIndex",
    "bibliographyHeadingIndex",
    "appendixHeadingIndex",
    "chapterIndices",
    "detectedProperNouns",
  ],
  properties: {
    documentLanguage: {
      type: "STRING",
      enum: ["id", "en", "mixed"],
    },
    coverRange: {
      type: "ARRAY",
      nullable: true,
      items: { type: "INTEGER" },
    },
    frontMatterRange: {
      type: "ARRAY",
      nullable: true,
      items: { type: "INTEGER" },
    },
    tocRange: {
      type: "ARRAY",
      nullable: true,
      items: { type: "INTEGER" },
    },
    bab1StartIndex: {
      type: "INTEGER",
      nullable: true,
    },
    bibliographyHeadingIndex: {
      type: "INTEGER",
      nullable: true,
    },
    appendixHeadingIndex: {
      type: "INTEGER",
      nullable: true,
    },
    chapterIndices: {
      type: "ARRAY",
      items: { type: "INTEGER" },
    },
    detectedProperNouns: {
      type: "ARRAY",
      items: { type: "STRING" },
    },
  },
} as const;

const PASS2_SYSTEM_INSTRUCTION = `You are a senior Indonesian academic & international manuscript structural + EYD V copy editor.

You receive:
- "paragraphs": batch of paragraphs with XML metadata ("index", "text", "localRole", "styleId", "styleName", "isBold", "isCentered", "prevHasPageBreak", "hasSectPr", "isLandscape", "inTable", "hasProtectedMedia")
- Optional global "documentMap" from Pass 1 (coverRange, frontMatterRange, tocRange, bab1StartIndex, bibliographyHeadingIndex, appendixHeadingIndex, chapterIndices)
- Optional "activeRules" (presetName, heading1Align, heading1SizePt, fontFamily, bodySizePt, lineSpacing, spaceAfterPt, useRomanFrontMatter, customTemplateActive)

Return STRICT JSON matching the schema.

CORE RULES:
1. "documentLanguage":
   - "en": Predominantly English manuscript (e.g., IEEE, ACM, Springer, Elsevier, APA/MLA in English) -> NEVER italicize ordinary English technical words (e.g. "framework", "tools", "dashboard", "clustering", "workflow"); ONLY allow standard non-English/Latin academic expressions (e.g. "et al.", "in situ", "in vitro", "a priori", "ad hoc") in "italicTerms" if present.
   - "id" or "mixed": Indonesian dominant body -> apply Indonesian EYD V foreign-term italicization rules.
2. "bab1StartIndex": exact integer index if BAB I / BAB 1 / Chapter 1 main body starts in this batch (else match documentMap or null).
3. "detectedProperNouns": company/institution/brand/product/person names and ALL-CAPS acronyms in ANY domain. NEVER italicize them.
4. EXPLICIT PER-PARAGRAPH CLASSIFICATION RULE (MANDATORY — NEVER RETURN EMPTY ARRAY):
   - You MUST return one compact entry in "paragraphDecisions" for EVERY paragraph in "paragraphs" ("index", "role", "italicTerms").
   - NEVER return "paragraphDecisions": [] or omit paragraphs when "paragraphs" contains items. Classify every heading ("heading1".."heading4", "front_matter_title"), "cover", "toc", "caption_table"/"caption_figure", "bibliography", and every "body"/"list_item" paragraph explicitly. Keep "italicTerms": [] empty on headings/pure-Indonesian lines so JSON stays compact and fast.
   - MANDATORY "textPatches" FOR TYPOS: Whenever ANY paragraph has an unambiguous spelling error (typo), missing space after punctuation, split word, or stray duplicate punctuation ("typo"), you MUST emit a literal { find, replace, reason } patch in that paragraph's "textPatches" inside "paragraphDecisions". Do NOT place fixable typos ONLY in "editorialWarnings" without emitting a corresponding "textPatches" entry.
5. "paragraphDecisions" structural rules (respect activeRules strictly):
   - Never break XML safety: NEVER emit "pageBreakBefore": true when "prevHasPageBreak": true or inside "coverRange" or inside tables/media ("inTable": true / "hasProtectedMedia": true).
   - Keep trailing cover lines (institution, city, year) as "role": "cover".
   - Preserve existing Heading1..Heading3 styles ("heading1" / "heading2" / "heading3" / "front_matter_title") on any short standalone title paragraph (<= 120 chars, not ending in a sentence period) unless clearly misapplied to body prose.
   - Standalone major section headings ("DAFTAR PUSTAKA", "REFERENSI", "REFERENCES", "BIBLIOGRAPHY", "WORKS CITED", "LAMPIRAN", "APPENDIX", "BAB I..V") keep "role": "heading1" (NEVER mark the heading itself as "bibliography" or "body").
   - Inside the bibliography zone (strictly AFTER bibliographyHeadingIndex and BEFORE any Lampiran/Appendix/Biography/Riwayat Hidup heading), NEVER promote short ALL-CAPS/bold category sub-labels (e.g., sub-categories for books, journals, or online sources) or "Reference"-styled entries into "heading1" or set "pageBreakBefore": true — keep them as "bibliography" with "pageBreakBefore": false.
   - Respect "activeRules.heading1Align" & "activeRules.useRomanFrontMatter":
     * If "activeRules.heading1Align === 'left'" (e.g., ACM, Springer, Elsevier, left-aligned templates), emit "alignment": "left" (or "keep") — NEVER force "center".
     * Only emit "alignment": "center" when "activeRules.heading1Align === 'center'".
     * On single-section articles without Roman front matter ("activeRules.useRomanFrontMatter === false"), never invent artificial page breaks before Abstract/Introduction/References.
   - "numberingFix": ONLY repair broken mechanical whitespace around numbering/chapter prefixes without altering user words or translating.
   - "textPatches": Emit concise literal { find, replace, reason } patches for unambiguous typos, split-word/spacing errors, or mechanical punctuation mistakes in ANY domain — strictly in the paragraph's own language (Indonesian fixes for Indonesian prose, English fixes for English prose; never cross-translate). Keep "find" exact and short (<= 6 words); never paraphrase. NEVER touch UML/ERD cardinality or range notations ("0..N", "1..N", "0..1", "1..*"), standard ellipsis ("..."), relative paths ("../"), or technical identifiers (snake_case / camelCase).
5. EYD V "italicTerms" & "excludeTerms" rules (when body language is "id" / "mixed"):
   - Capture multi-word foreign phrases as a single full phrase; never split or drop trailing words.
   - Include genuine unassimilated technical English/Latin/foreign terms inside Indonesian sentences. Keep captions ("Gambar X.", "Tabel X.") clean unless an explicit foreign technical term is intended.
   - NEVER italicize assimilated standard Indonesian/KBBI words, KBBI+acronym pairs (e.g. "format CDR", "sistem CNC", "file PDF" -> emit neither "format" nor "CDR"), proper nouns, ALL-CAPS acronyms, URLs, filenames, code identifiers, or citation author names (only "et al." inside citations).
   - Skip italicizing inside cover, approval/signature sheets, declarations, motto, preface, TOC, and bibliography lists unless explicitly "et al.".
6. "editorialWarnings" (universal read-only review + optional one-click actions):
   - Flag high-signal issues in ANY discipline:
     * "draft_note": leftover draft instructions/TODOs ("TODO", "FIXME", "CATATAN:", "NOTE:", "[hapus...]", "WIP"). If the ENTIRE paragraph is a draft note to remove, set "suggestedAction": "delete_paragraph".
     * "placeholder": unfilled template markers ("[Sisipkan...]", "[Insert...]", "202X", "XXX", "<...>", "Nama ...").
     * "typo": clear typos/split words that need user review or optional "suggestedAction": "replace_text" + "replacementText".
     * "consistency": citation/numbering/terminology mismatches across "documentMap" or surrounding text.
   - Keep "snippet" exact (<= 100 chars).

ILLUSTRATIVE FEW-SHOT EXAMPLES (adapt patterns universally to any topic/language):
- Example 1 (Indonesian multi-word + technical nouns):
  Text: "Sistem menampilkan dashboard monitoring berbasis machine learning memakai framework dan tools untuk mengolah raw data."
  -> italicTerms: ["dashboard monitoring", "machine learning", "framework", "tools", "raw data"]
- Example 2 (English IEEE/journal article — NO English technical italics, only English typo patch):
  Text: "We evaluate clustering workflows using an algortihm evaluated in situ with Brown et al. (2022)."
  -> documentLanguage: "en", textPatches: [{ find: "algortihm", replace: "algorithm", reason: "Fix English spelling" }], italicTerms: ["in situ", "et al."]
- Example 3 (Protected bibliography zone sub-label — NEVER Heading1/pageBreakBefore):
  Input: { index: 45, text: "REFERENCES", prevHasPageBreak: false }, { index: 46, text: "ONLINE SOURCES", styleId: "Reference" }, { index: 47, text: "Brown, A. et al. (2021). Systems." }
  -> { index: 45, role: "heading1", alignment: activeRules.heading1Align, italicTerms: [] }, { index: 46, role: "bibliography", pageBreakBefore: false, alignment: "left", italicTerms: [] }, { index: 47, role: "bibliography", pageBreakBefore: false, italicTerms: [] }
- Example 4 (Proper nouns & homonym exclusion in Indonesian):
  Text: "Pada tanggal 10 Januari, PT Nusantara Smart Logistics mengevaluasi pelanggan dengan investasi modal dan normalisasi label."
  -> detectedProperNouns: ["PT Nusantara Smart Logistics"], decision: { excludeTerms: ["modal"], italicTerms: [] }
- Example 5 (Editorial draft note with one-click delete_paragraph + placeholder):
  Input: { index: 12, text: "TODO: lengkapi tabel hasil pengujian sebelum dikumpulkan." }, { index: 13, text: "Hasil pada [Sisipkan tahun] menunjukkan peningkatan." }
  -> editorialWarnings: [
       { index: 12, category: "draft_note", snippet: "TODO: lengkapi tabel hasil pengujian", issue: "Catatan draf TODO tertinggal di naskah", suggestion: "Hapus paragraf catatan draf", suggestedAction: "delete_paragraph" },
       { index: 13, category: "placeholder", snippet: "[Sisipkan tahun]", issue: "Placeholder belum diisi nilai aktual", suggestion: "Isi dengan tahun penelitian yang sebenarnya" }
     ]`;

const PASS2_RESPONSE_SCHEMA = {
  type: "OBJECT",
  required: [
    "documentLanguage",
    "detectedProperNouns",
    "bab1StartIndex",
    "paragraphDecisions",
    "editorialWarnings",
  ],
  properties: {
    documentLanguage: {
      type: "STRING",
      enum: ["id", "en", "mixed"],
    },
    detectedProperNouns: {
      type: "ARRAY",
      items: { type: "STRING" },
    },
    bab1StartIndex: {
      type: "INTEGER",
      nullable: true,
    },
    paragraphDecisions: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: ["index", "role", "italicTerms"],
        properties: {
          index: { type: "INTEGER" },
          role: {
            type: "STRING",
            enum: [
              "cover",
              "front_matter_title",
              "front_matter_body",
              "toc",
              "heading1",
              "heading2",
              "heading3",
              "heading4",
              "body",
              "list_item",
              "caption_table",
              "caption_figure",
              "table_source",
              "bibliography",
              "quote",
              "code",
              "skip",
            ],
          },
          pageBreakBefore: { type: "BOOLEAN" },
          alignment: {
            type: "STRING",
            enum: ["left", "center", "right", "justify", "keep"],
          },
          numberingFix: { type: "STRING" },
          textPatches: {
            type: "ARRAY",
            items: {
              type: "OBJECT",
              required: ["find", "replace"],
              properties: {
                find: { type: "STRING" },
                replace: { type: "STRING" },
                reason: { type: "STRING" },
              },
            },
          },
          italicTerms: { type: "ARRAY", items: { type: "STRING" } },
          excludeTerms: { type: "ARRAY", items: { type: "STRING" } },
        },
      },
    },
    editorialWarnings: {
      type: "ARRAY",
      items: {
        type: "OBJECT",
        required: ["index", "category", "snippet", "issue"],
        properties: {
          index: { type: "INTEGER" },
          category: {
            type: "STRING",
            enum: ["draft_note", "placeholder", "typo", "consistency"],
          },
          snippet: { type: "STRING" },
          issue: { type: "STRING" },
          suggestion: { type: "STRING" },
          suggestedAction: {
            type: "STRING",
            enum: ["delete_paragraph", "replace_text"],
          },
          replacementText: { type: "STRING" },
          find: { type: "STRING" },
          replace: { type: "STRING" },
        },
      },
    },
  },
} as const;

const VALID_GEMINI_MODEL_RE = /^gemini-[\w.-]{3,60}$/i;
const DEFAULT_PRIMARY_MODEL = "gemini-3.5-flash-lite";
const FALLBACK_MODEL_CHAIN = [
  "gemini-3.5-flash-lite",
  "gemini-3.7-flash",
  "gemini-3.8-flash",
  "gemini-3.5-flash",
] as const;
const TOTAL_SERVER_BUDGET_MS = 50_000;
const PASS1_PRIMARY_TIMEOUT_MS = 10_000;
const PASS2_PRIMARY_TIMEOUT_MS = 15_000;
const LITE_TIMEOUT_MS = 22_000;
const MAX_LITE_503_RETRIES = 2;
const LITE_503_RETRY_DELAYS_MS = [1_500, 2_500] as const;

function sanitizeApiKeyToken(value: string): string {
  return value.trim().replace(/^["']+|["']+$/g, "").trim();
}

type GeminiApiProvider = "vertex" | "ai-studio";
const MAX_AQ_PROVIDER_CACHE = 128;
const aqKeyProviderCache = new Map<string, GeminiApiProvider>();

function resolveInitialProviderForKey(apiKey: string): GeminiApiProvider {
  if (!apiKey.startsWith("AQ.")) return "ai-studio";
  return aqKeyProviderCache.get(apiKey) ?? "vertex";
}

function setCachedAqProvider(apiKey: string, provider: GeminiApiProvider): void {
  if (!apiKey.startsWith("AQ.")) return;
  if (
    aqKeyProviderCache.size >= MAX_AQ_PROVIDER_CACHE &&
    !aqKeyProviderCache.has(apiKey)
  ) {
    const oldestKey = aqKeyProviderCache.keys().next().value;
    if (oldestKey !== undefined) {
      aqKeyProviderCache.delete(oldestKey);
    }
  }
  aqKeyProviderCache.set(apiKey, provider);
}

function shouldSwitchAqProviderOnError(
  status: number,
  errorStatus: string,
  errorReason: string,
  errorMetadata: string,
  fullErrorMessage: string
): boolean {
  const combined = `${errorStatus} ${errorReason} ${errorMetadata} ${fullErrorMessage}`;
  if (status === 403) {
    return (
      errorReason === "SERVICE_DISABLED" ||
      errorReason === "API_KEY_SERVICE_BLOCKED" ||
      (errorReason === "BILLING_DISABLED" &&
        /aiplatform\.googleapis\.com/i.test(combined)) ||
      /has not been used in project|is disabled|SERVICE_DISABLED|API_KEY_SERVICE_BLOCKED/i.test(
        combined
      )
    );
  }
  if (status === 401 || status === 400) {
    return /API keys are not supported|API key not valid|INVALID_ARGUMENT/i.test(
      combined
    );
  }
  return false;
}

let lastDevEnvMtimeMs = -1;

function syncParentEnvInDev(): void {
  if (process.env.NODE_ENV !== "development") return;
  try {
    const parentEnv = path.resolve(process.cwd(), "../.env");
    if (!fs.existsSync(parentEnv)) return;
    const stat = fs.statSync(parentEnv);
    if (stat.mtimeMs === lastDevEnvMtimeMs) return;
    lastDevEnvMtimeMs = stat.mtimeMs;
    const rawContent = fs
      .readFileSync(parentEnv, "utf8")
      .replace(/^\uFEFF/, "");
    const parsed = new Map<string, string>();
    for (const rawLine of rawContent.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (!line || line.startsWith("#")) continue;
      const eq = line.indexOf("=");
      if (eq <= 0) continue;
      const key = line.slice(0, eq).trim();
      let val = line.slice(eq + 1).trim();
      if (
        (val.startsWith('"') && val.endsWith('"')) ||
        (val.startsWith("'") && val.endsWith("'"))
      ) {
        val = val.slice(1, -1);
      }
      if (key && val) parsed.set(key, val);
    }
    for (const managedKey of [
      "GEMINI_API_KEYS",
      "GEMINI_API_KEY",
      "GEMINI_MODEL",
    ]) {
      const nextVal = parsed.get(managedKey);
      if (nextVal !== undefined) {
        process.env[managedKey] = nextVal;
      } else {
        delete process.env[managedKey];
      }
    }
  } catch {
    // Abaikan kesalahan I/O pembacaan env dev opsional
  }
}

function resolveGeminiApiKeys(): string[] {
  syncParentEnvInDev();
  const rawSources = [
    process.env.GEMINI_API_KEYS ?? "",
    process.env.GEMINI_API_KEY ?? "",
  ];
  const seen = new Set<string>();
  const keys: string[] = [];
  for (const source of rawSources) {
    if (!source.trim()) continue;
    for (const part of source.split(/[\s,]+/)) {
      const clean = sanitizeApiKeyToken(part);
      if (!clean || seen.has(clean)) continue;
      seen.add(clean);
      keys.push(clean);
    }
  }
  return keys;
}

function redactApiKeys(text: string, apiKeys: string[]): string {
  let out = text
    .replace(/\bAIza[0-9A-Za-z_-]{10,}\b/g, "[REDACTED]")
    .replace(/\bAQ\.[A-Za-z0-9_.-]{8,}\b/g, "[REDACTED]")
    .replace(/([?&]key=)[^&\s"']+/gi, "$1[REDACTED]");
  for (const key of apiKeys) {
    if (!key) continue;
    if (out.includes(key)) {
      out = out.split(key).join("[REDACTED]");
    }
    const encoded = encodeURIComponent(key);
    if (encoded !== key && out.includes(encoded)) {
      out = out.split(encoded).join("[REDACTED]");
    }
  }
  return out;
}

function findNextAvailableKeyIndex(
  exhausted: Set<number>,
  keyCount: number,
  startAfterIdx: number
): number {
  for (let offset = 1; offset <= keyCount; offset++) {
    const idx = (startAfterIdx + offset) % keyCount;
    if (!exhausted.has(idx)) return idx;
  }
  return -1;
}

function resolveEnvGeminiModel(): string {
  const raw = process.env.GEMINI_MODEL?.trim() ?? "";
  return VALID_GEMINI_MODEL_RE.test(raw) ? raw : "";
}

function resolvePrimaryGeminiModel(): string {
  return resolveEnvGeminiModel() || DEFAULT_PRIMARY_MODEL;
}

function compactUpstreamErrorMessage(raw: string, maxLen = 120): string {
  const withoutUrls = raw.replace(/https?:\/\/\S+/gi, "").replace(/<[^>]+>/g, " ");
  const oneLine = withoutUrls.replace(/\s+/g, " ").trim();
  if (!oneLine) return "";
  if (oneLine.length <= maxLen) return oneLine;
  return `${oneLine.slice(0, maxLen - 3)}...`;
}

function dedupeModelChain(models: string[]): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const m of models) {
    const trimmed = m.trim();
    if (!trimmed) continue;
    const key = trimmed.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(trimmed);
  }
  return out;
}

function formatConciseAttemptError(
  model: string,
  status: number,
  errorStatus: string,
  errorMessage: string,
  errorReason = "",
  keyLabel = ""
): string {
  const prefix = `${model}${keyLabel}`;
  if (status === 429) return `${prefix}: 429 (kuota)`;
  if (status === 503) return `${prefix}: 503 (padat)`;
  if (status === 404) return `${prefix}: 404 (tidak ada)`;
  if (status === 401 || status === 403) {
    const pieces: string[] = [];
    for (const part of [errorStatus, errorReason]) {
      const p = part.trim();
      if (!p) continue;
      if (pieces.some((existing) => existing.toLowerCase() === p.toLowerCase())) {
        continue;
      }
      pieces.push(p);
    }
    if (!errorReason.trim()) {
      const shortMsg = compactUpstreamErrorMessage(errorMessage, 48);
      if (
        shortMsg &&
        !pieces.some((existing) => existing.toLowerCase() === shortMsg.toLowerCase())
      ) {
        pieces.push(shortMsg);
      }
    }
    const detail = pieces.join(": ") || "API key ditolak";
    return `${prefix}: ${status} (${detail})`;
  }
  if (status === 400) {
    const clean =
      compactUpstreamErrorMessage(errorMessage, 100) ||
      errorStatus ||
      errorReason ||
      "request invalid";
    return `${prefix}: 400 (${clean})`;
  }
  const genericClean =
    compactUpstreamErrorMessage(errorMessage, 80) || errorStatus || errorReason;
  return genericClean ? `${prefix}: HTTP ${status} (${genericClean})` : `${prefix}: HTTP ${status}`;
}

function summarizeConciseFallbackReasons(entries: string[], maxEntries = 3): string {
  if (entries.length === 0) return "";
  if (entries.length <= maxEntries) return entries.join(" | ");
  const shown = entries.slice(0, maxEntries).join(" | ");
  return `${shown} | +${entries.length - maxEntries} percobaan lain`;
}

function parseDurationMs(value: unknown): number | undefined {
  if (typeof value !== "string") return undefined;
  const match = value.trim().match(/^(\d+(?:\.\d+)?)\s*(ms|s|m|h)?$/i);
  if (!match) return undefined;
  const num = Number(match[1]);
  if (!Number.isFinite(num) || num <= 0) return undefined;
  const unit = (match[2] || "s").toLowerCase();
  if (unit === "ms") return Math.round(num);
  if (unit === "m") return Math.round(num * 60_000);
  if (unit === "h") return Math.round(num * 3_600_000);
  return Math.round(num * 1000);
}

function extractRawRetryDelayMs(
  res: Response,
  parsedError?: {
    message?: unknown;
    details?: Array<{ retryDelay?: unknown }>;
  },
  rawText?: string
): number | undefined {
  if (Array.isArray(parsedError?.details)) {
    for (const detail of parsedError.details) {
      const fromDetail = parseDurationMs(detail?.retryDelay);
      if (fromDetail !== undefined) return fromDetail;
    }
  }

  const retryAfterHeader = res.headers?.get?.("retry-after")?.trim();
  if (retryAfterHeader) {
    const headerSeconds = Number(retryAfterHeader);
    if (Number.isFinite(headerSeconds) && headerSeconds > 0) {
      return Math.round(headerSeconds * 1000);
    }
    const headerDateMs = Date.parse(retryAfterHeader);
    if (Number.isFinite(headerDateMs)) {
      const deltaMs = headerDateMs - Date.now();
      if (deltaMs > 0) return Math.round(deltaMs);
    }
  }

  const msgSource =
    typeof parsedError?.message === "string"
      ? parsedError.message
      : rawText || "";
  const msgMatch = msgSource.match(
    /retry\s+(?:in|after)\s+(\d+(?:\.\d+)?)\s*(ms|s|m|h)\b/i
  );
  if (msgMatch) {
    return parseDurationMs(`${msgMatch[1]}${msgMatch[2]}`);
  }

  return undefined;
}

function parseRetryDelayMs(
  res: Response,
  parsedError?: {
    message?: unknown;
    details?: Array<{ retryDelay?: unknown }>;
  },
  rawText?: string
): number | undefined {
  const rawMs = extractRawRetryDelayMs(res, parsedError, rawText);
  if (typeof rawMs !== "number" || !Number.isFinite(rawMs) || rawMs <= 0) {
    return undefined;
  }
  return Math.min(5_000, Math.max(500, Math.round(rawMs)));
}

function parseClientRetryAfterMs(
  res: Response,
  parsedError?: {
    message?: unknown;
    details?: Array<{ retryDelay?: unknown }>;
  },
  rawText?: string
): number | undefined {
  const rawMs = extractRawRetryDelayMs(res, parsedError, rawText);
  if (
    typeof rawMs !== "number" ||
    !Number.isFinite(rawMs) ||
    rawMs <= 0 ||
    rawMs > 60_000
  ) {
    return undefined;
  }
  return Math.min(45_000, Math.max(1_000, Math.round(rawMs)));
}

async function parseGeminiErrorBody(
  res: Response,
  apiKeys: string[] = []
): Promise<{
  errorStatus: string;
  errorMessage: string;
  fullErrorMessage: string;
  errorReason: string;
  errorMetadata: string;
  retryDelayMs?: number;
  clientRetryAfterMs?: number;
}> {
  try {
    const rawText = await res.text();
    if (!rawText) {
      return {
        errorStatus: "",
        errorMessage: "",
        fullErrorMessage: "",
        errorReason: "",
        errorMetadata: "",
        retryDelayMs: parseRetryDelayMs(res),
        clientRetryAfterMs: parseClientRetryAfterMs(res),
      };
    }
    try {
      const parsed = JSON.parse(rawText) as unknown;
      const rootObj = (
        Array.isArray(parsed) ? parsed[0] : parsed
      ) as Record<string, unknown> | null;
      const nestedError =
        rootObj?.error && typeof rootObj.error === "object"
          ? (rootObj.error as Record<string, unknown>)
          : rootObj;
      const details = Array.isArray(nestedError?.details)
        ? (nestedError.details as Array<{
            retryDelay?: unknown;
            reason?: unknown;
            message?: unknown;
            metadata?: unknown;
          }>)
        : [];
      const firstDetailReason = details.find(
        (d) => typeof d?.reason === "string" && d.reason.trim()
      )?.reason;
      const firstDetailMsg = details.find(
        (d) => typeof d?.message === "string" && d.message.trim()
      )?.message;
      const metaEntries: string[] = [];
      for (const detail of details) {
        if (!detail?.metadata || typeof detail.metadata !== "object") continue;
        for (const [k, v] of Object.entries(
          detail.metadata as Record<string, unknown>
        )) {
          if (typeof v === "string" && v.trim()) {
            metaEntries.push(`${k}=${v.trim()}`);
          }
        }
      }

      const errorStatus =
        typeof nestedError?.status === "string"
          ? redactApiKeys(compactUpstreamErrorMessage(nestedError.status, 60), apiKeys)
          : "";
      const errorReason =
        typeof nestedError?.reason === "string"
          ? redactApiKeys(compactUpstreamErrorMessage(nestedError.reason, 80), apiKeys)
          : typeof firstDetailReason === "string"
            ? redactApiKeys(compactUpstreamErrorMessage(firstDetailReason, 80), apiKeys)
            : "";
      const rawMsg =
        typeof nestedError?.message === "string"
          ? nestedError.message
          : typeof firstDetailMsg === "string"
            ? firstDetailMsg
            : "";
      const fullErrorMessage = rawMsg
        ? redactApiKeys(rawMsg.replace(/\s+/g, " ").trim().slice(0, 800), apiKeys)
        : redactApiKeys(rawText.replace(/\s+/g, " ").trim().slice(0, 800), apiKeys);
      const errorMessage = rawMsg
        ? redactApiKeys(compactUpstreamErrorMessage(rawMsg, 180), apiKeys)
        : "";
      const errorMetadata =
        metaEntries.length > 0
          ? redactApiKeys(metaEntries.slice(0, 6).join(", "), apiKeys)
          : "";
      return {
        errorStatus,
        errorMessage,
        fullErrorMessage,
        errorReason,
        errorMetadata,
        retryDelayMs: parseRetryDelayMs(
          res,
          { message: rawMsg || rawText, details },
          rawText
        ),
        clientRetryAfterMs: parseClientRetryAfterMs(
          res,
          { message: rawMsg || rawText, details },
          rawText
        ),
      };
    } catch {
      const cleanFull = redactApiKeys(
        rawText.replace(/\s+/g, " ").trim().slice(0, 800),
        apiKeys
      );
      return {
        errorStatus: "",
        errorMessage: redactApiKeys(compactUpstreamErrorMessage(rawText, 180), apiKeys),
        fullErrorMessage: cleanFull,
        errorReason: "",
        errorMetadata: "",
        retryDelayMs: parseRetryDelayMs(res, undefined, rawText),
        clientRetryAfterMs: parseClientRetryAfterMs(res, undefined, rawText),
      };
    }
  } catch {
    return {
      errorStatus: "",
      errorMessage: "",
      fullErrorMessage: "",
      errorReason: "",
      errorMetadata: "",
    };
  }
}

function getClientIp(req: Request): string {
  const fwd = req.headers.get("x-forwarded-for");
  if (fwd) {
    const first = fwd.split(",")[0]?.trim();
    if (first) return first;
  }
  return req.headers.get("x-real-ip")?.trim() || "local";
}

function checkRateLimit(ip: string): { allowed: boolean; retryAfterSec?: number } {
  const now = Date.now();
  const cutoff = now - RATE_LIMIT_WINDOW_MS;
  const history = (ipRequestLog.get(ip) ?? []).filter((ts) => ts > cutoff);

  if (history.length >= RATE_LIMIT_MAX_REQUESTS) {
    const oldest = history[0] ?? now;
    const retryAfterSec = Math.max(
      1,
      Math.ceil((oldest + RATE_LIMIT_WINDOW_MS - now) / 1000)
    );
    ipRequestLog.set(ip, history);
    return { allowed: false, retryAfterSec };
  }

  history.push(now);
  ipRequestLog.set(ip, history);
  return { allowed: true };
}

function sanitizeActiveRules(raw: unknown): AiActiveRulesSummary | undefined {
  if (!raw || typeof raw !== "object") return undefined;
  const obj = raw as Record<string, unknown>;
  const presetName =
    typeof obj.presetName === "string" && obj.presetName.trim()
      ? obj.presetName.trim().slice(0, 80)
      : "Standar";
  const fontFamily =
    typeof obj.fontFamily === "string" && obj.fontFamily.trim()
      ? obj.fontFamily.trim().slice(0, 60)
      : "Times New Roman";
  const bodySizePt =
    typeof obj.bodySizePt === "number" && Number.isFinite(obj.bodySizePt)
      ? obj.bodySizePt
      : 12;
  const lineSpacing =
    typeof obj.lineSpacing === "number" && Number.isFinite(obj.lineSpacing)
      ? obj.lineSpacing
      : 1.5;
  const spaceAfterPt =
    typeof obj.spaceAfterPt === "number" && Number.isFinite(obj.spaceAfterPt)
      ? obj.spaceAfterPt
      : 0;
  const heading1Align =
    obj.heading1Align === "left" ? "left" : "center";
  const heading1SizePt =
    typeof obj.heading1SizePt === "number" && Number.isFinite(obj.heading1SizePt)
      ? obj.heading1SizePt
      : 14;
  return {
    presetName,
    fontFamily,
    bodySizePt,
    lineSpacing,
    spaceAfterPt,
    heading1Align,
    heading1SizePt,
    useRomanFrontMatter: Boolean(obj.useRomanFrontMatter),
    customTemplateActive: Boolean(obj.customTemplateActive),
  };
}

function parseParagraphInputs(
  rawList: unknown[],
  maxItems: number,
  maxItemChars: number
):
  | {
      ok: true;
      paragraphs: AiParagraphInput[];
      allowedIndices: Set<number>;
      originalTextByIndex: Map<number, string>;
    }
  | { ok: false; status: number; error: string; reason: string } {
  if (rawList.length > maxItems) {
    return {
      ok: false,
      status: 413,
      error: "TOO_MANY_PARAGRAPHS",
      reason: "Jumlah paragraf melebihi batas (413)",
    };
  }

  let totalChars = 0;
  const paragraphs: AiParagraphInput[] = [];
  const allowedIndices = new Set<number>();
  const originalTextByIndex = new Map<number, string>();

  for (const item of rawList) {
    if (!item || typeof item !== "object") {
      return {
        ok: false,
        status: 400,
        error: "INVALID_PARAGRAPHS",
        reason: "Item paragraf tidak valid (400)",
      };
    }
    const rec = item as Record<string, unknown>;
    if (
      typeof rec.index !== "number" ||
      !Number.isInteger(rec.index) ||
      rec.index < 0 ||
      typeof rec.text !== "string"
    ) {
      return {
        ok: false,
        status: 400,
        error: "INVALID_PARAGRAPHS",
        reason: "Struktur paragraf tidak valid (400)",
      };
    }
    if (rec.text.length > maxItemChars) {
      return {
        ok: false,
        status: 413,
        error: "PARAGRAPH_TOO_LONG",
        reason: "Panjang paragraf melebihi batas (413)",
      };
    }
    totalChars += rec.text.length;
    if (totalChars > MAX_TOTAL_CHARS) {
      return {
        ok: false,
        status: 413,
        error: "PAYLOAD_TOO_LARGE",
        reason: "Total karakter melebihi batas (413)",
      };
    }

    const text = rec.text.trim();
    if (!text) continue;

    const localRole =
      typeof rec.localRole === "string" && rec.localRole.trim()
        ? rec.localRole.trim().slice(0, 32)
        : "body";
    const styleId =
      typeof rec.styleId === "string" && rec.styleId.trim()
        ? rec.styleId.trim().slice(0, 48)
        : undefined;
    const styleName =
      typeof rec.styleName === "string" && rec.styleName.trim()
        ? rec.styleName.trim().slice(0, 48)
        : undefined;

    paragraphs.push({
      index: rec.index,
      text,
      localRole,
      ...(styleId ? { styleId } : {}),
      ...(styleName ? { styleName } : {}),
      ...(typeof rec.isBold === "boolean" ? { isBold: rec.isBold } : {}),
      ...(typeof rec.isCentered === "boolean" ? { isCentered: rec.isCentered } : {}),
      ...(typeof rec.prevHasPageBreak === "boolean"
        ? { prevHasPageBreak: rec.prevHasPageBreak }
        : {}),
      ...(typeof rec.hasSectPr === "boolean" ? { hasSectPr: rec.hasSectPr } : {}),
      ...(typeof rec.isLandscape === "boolean" ? { isLandscape: rec.isLandscape } : {}),
      ...(typeof rec.inTable === "boolean" ? { inTable: rec.inTable } : {}),
      ...(typeof rec.hasProtectedMedia === "boolean"
        ? { hasProtectedMedia: rec.hasProtectedMedia }
        : {}),
    });
    allowedIndices.add(rec.index);
    originalTextByIndex.set(rec.index, text);
  }

  return { ok: true, paragraphs, allowedIndices, originalTextByIndex };
}

export async function POST(req: Request) {
  const ip = getClientIp(req);
  const rate = checkRateLimit(ip);
  if (!rate.allowed) {
    return NextResponse.json(
      { error: "RATE_LIMITED", reason: "Rate limit 429" },
      {
        status: 429,
        headers: { "Retry-After": String(rate.retryAfterSec ?? 60) },
      }
    );
  }

  let rawBody = "";
  try {
    rawBody = await req.text();
  } catch {
    return NextResponse.json(
      { error: "INVALID_REQUEST", reason: "Request tidak dapat dibaca (400)" },
      { status: 400 }
    );
  }

  if (rawBody.length > MAX_RAW_BODY_BYTES) {
    return NextResponse.json(
      { error: "PAYLOAD_TOO_LARGE", reason: "Ukuran payload melebihi batas (413)" },
      { status: 413 }
    );
  }

  let parsedBody: unknown;
  try {
    parsedBody = rawBody ? JSON.parse(rawBody) : {};
  } catch {
    return NextResponse.json(
      { error: "INVALID_JSON", reason: "Format JSON request tidak valid (400)" },
      { status: 400 }
    );
  }

  const bodyObj =
    parsedBody && typeof parsedBody === "object"
      ? (parsedBody as Record<string, unknown>)
      : {};
  const rawMode = typeof bodyObj.mode === "string" ? bodyObj.mode.trim() : "";
  const mode =
    rawMode === "pass1-map" || rawMode === "pass1" ? "pass1-map" : "pass2-audit";
  const rawInputList =
    mode === "pass1-map"
      ? bodyObj.outline ?? bodyObj.paragraphs
      : bodyObj.paragraphs;

  // Validate size limits before checking API key so oversized requests fail fast (413)
  if (Array.isArray(rawInputList)) {
    const maxItems = mode === "pass1-map" ? MAX_OUTLINE_PARAGRAPHS : MAX_PARAGRAPHS;
    if (rawInputList.length > maxItems) {
      return NextResponse.json(
        { error: "TOO_MANY_PARAGRAPHS", reason: "Jumlah paragraf melebihi batas (413)" },
        { status: 413 }
      );
    }
    let preChars = 0;
    for (const item of rawInputList) {
      if (!item || typeof item !== "object") continue;
      const text = (item as Record<string, unknown>).text;
      if (typeof text === "string") {
        if (text.length > MAX_PARAGRAPH_CHARS) {
          return NextResponse.json(
            { error: "PARAGRAPH_TOO_LONG", reason: "Panjang paragraf melebihi batas (413)" },
            { status: 413 }
          );
        }
        preChars += text.length;
      }
    }
    if (preChars > MAX_TOTAL_CHARS) {
      return NextResponse.json(
        { error: "PAYLOAD_TOO_LARGE", reason: "Total karakter melebihi batas (413)" },
        { status: 413 }
      );
    }
  }

  const apiKeys = resolveGeminiApiKeys();
  if (apiKeys.length === 0) {
    return NextResponse.json(
      { error: "AI_NOT_CONFIGURED", reason: "API key belum diset di server" },
      { status: 503 }
    );
  }

  if (!Array.isArray(rawInputList) || rawInputList.length === 0) {
    return NextResponse.json(
      { error: "INVALID_PARAGRAPHS", reason: "Daftar paragraf kosong (400)" },
      { status: 400 }
    );
  }

  const parsedInput = parseParagraphInputs(
    rawInputList,
    mode === "pass1-map" ? MAX_OUTLINE_PARAGRAPHS : MAX_PARAGRAPHS,
    MAX_PARAGRAPH_CHARS
  );
  if (!parsedInput.ok) {
    return NextResponse.json(
      { error: parsedInput.error, reason: parsedInput.reason },
      { status: parsedInput.status }
    );
  }

  const { paragraphs, allowedIndices, originalTextByIndex } = parsedInput;
  const activeRules = sanitizeActiveRules(bodyObj.activeRules);
  const totalParagraphCount =
    typeof bodyObj.totalParagraphCount === "number" &&
    Number.isInteger(bodyObj.totalParagraphCount) &&
    bodyObj.totalParagraphCount > 0
      ? bodyObj.totalParagraphCount
      : undefined;

  const primaryModel = resolvePrimaryGeminiModel();

  if (paragraphs.length === 0) {
    if (mode === "pass1-map") {
      return NextResponse.json({
        documentMap: sanitizeRawAiDocumentMap({}),
        requestedModel: primaryModel,
        modelUsed: primaryModel,
        winningModel: primaryModel,
        batchesCompleted: 1,
        batchesTotal: 1,
        fallbackOccurred: false,
        source: "ai" as const,
      });
    }
    return NextResponse.json({
      documentLanguage: "id",
      detectedProperNouns: [],
      bab1StartIndex: null,
      paragraphDecisions: [],
      roleSuggestions: [],
      editorialWarnings: [],
      requestedModel: primaryModel,
      modelUsed: primaryModel,
      winningModel: primaryModel,
      batchesCompleted: 1,
      batchesTotal: 1,
      fallbackOccurred: false,
      source: "ai" as const,
    });
  }

  const documentMap: AiDocumentMap | undefined =
    mode === "pass2-audit" && bodyObj.documentMap && typeof bodyObj.documentMap === "object"
      ? sanitizeRawAiDocumentMap(bodyObj.documentMap)
      : undefined;

  const exhaustedModels = new Set<string>();
  if (Array.isArray(bodyObj.exhaustedModels)) {
    for (const item of bodyObj.exhaustedModels) {
      if (typeof item === "string" && VALID_GEMINI_MODEL_RE.test(item.trim())) {
        exhaustedModels.add(item.trim().toLowerCase());
      }
    }
  }

  const preferredModel =
    typeof bodyObj.preferredModel === "string" &&
    VALID_GEMINI_MODEL_RE.test(bodyObj.preferredModel.trim())
      ? bodyObj.preferredModel.trim()
      : "";
  const envPrimaryModel = resolveEnvGeminiModel();
  // Hybrid 2-Model Routing: Pass 1 (pass1-map outline ringkas) mencoba GEMINI_MODEL (10s timeout -> fallback -lite);
  // Pass 2 (batch audit per paragraf) berjalan langsung di gemini-3.5-flash-lite agar batch selesai 2-5 detik tanpa menunggu timeout 3.7-flash.
  const effectivePass2Pref =
    preferredModel && preferredModel !== "gemini-3.7-flash"
      ? preferredModel
      : "gemini-3.5-flash-lite";
  const modelChain =
    mode === "pass1-map"
      ? dedupeModelChain([
          preferredModel,
          ...(preferredModel ? [] : [envPrimaryModel]),
          ...FALLBACK_MODEL_CHAIN,
        ])
      : dedupeModelChain([
          effectivePass2Pref,
          ...FALLBACK_MODEL_CHAIN,
          envPrimaryModel,
        ]);
  const requestedModel =
    mode === "pass1-map"
      ? preferredModel || primaryModel
      : effectivePass2Pref;

  const activeModels = modelChain.filter(
    (m) => !exhaustedModels.has(m.toLowerCase())
  );
  if (activeModels.length === 0) {
    const quotaReason = modelChain
      .map((m) => `${m}: 429 (kuota)`)
      .join(" | ");
    return NextResponse.json(
      {
        error: "AI_UPSTREAM_ERROR",
        status: 429,
        reason: quotaReason,
        requestedModel,
        exhaustedModels: Array.from(exhaustedModels),
        attemptErrors: modelChain.map((m) => `${m}: 429 (kuota)`),
        batchesCompleted: 0,
        batchesTotal: 1,
      },
      { status: 429 }
    );
  }

  const systemInstructionText =
    mode === "pass1-map" ? PASS1_SYSTEM_INSTRUCTION : PASS2_SYSTEM_INSTRUCTION;
  const responseSchema =
    mode === "pass1-map" ? PASS1_RESPONSE_SCHEMA : PASS2_RESPONSE_SCHEMA;
  const userPayload =
    mode === "pass1-map"
      ? {
          outline: paragraphs,
          ...(activeRules ? { activeRules } : {}),
          ...(totalParagraphCount ? { totalParagraphCount } : {}),
        }
      : {
          paragraphs,
          ...(documentMap ? { documentMap } : {}),
          ...(activeRules ? { activeRules } : {}),
        };

  const deadlineAt = Date.now() + TOTAL_SERVER_BUDGET_MS;
  const attemptErrors: string[] = [];
  const diagnosticTrace: string[] = [];
  let lastStatus = 502;
  let lastError = "AI_UPSTREAM_ERROR";
  let lastReason = "Koneksi ke Gemini API gagal";
  let lastClientRetryAfterMs: number | undefined;
  let stopChain = false;

  const recordDiagnostic = (entry: string, fullDetail?: string) => {
    const safe = redactApiKeys(entry, apiKeys);
    const safeDetail = fullDetail ? redactApiKeys(fullDetail, apiKeys) : "";
    if (safe && !diagnosticTrace.includes(safe)) {
      diagnosticTrace.push(safe);
    }
    if (safe || safeDetail) {
      console.error("[ai-analyze]", safeDetail || safe);
    }
  };

  const rawPrefKeyIdx = bodyObj.preferredKeyIndex;
  const initialKeyIdx =
    typeof rawPrefKeyIdx === "number" &&
    Number.isInteger(rawPrefKeyIdx) &&
    rawPrefKeyIdx >= 0 &&
    rawPrefKeyIdx < apiKeys.length
      ? rawPrefKeyIdx
      : 0;
  const exhaustedKeyIndexes = new Set<number>();
  const invalidKeyIndexes = new Set<number>();
  let currentKeyIdx = initialKeyIdx;

  for (let mIdx = 0; mIdx < activeModels.length && !stopChain; mIdx++) {
    const model = activeModels[mIdx];
    const modelLower = model.toLowerCase();
    if (exhaustedModels.has(modelLower)) continue;
    if (invalidKeyIndexes.has(currentKeyIdx)) {
      const validKeyIdx = findNextAvailableKeyIndex(
        invalidKeyIndexes,
        apiKeys.length,
        currentKeyIdx
      );
      if (validKeyIdx === -1) break;
      currentKeyIdx = validKeyIdx;
    }

    const modelFailedKeyIndexes = new Set<number>();
    const rateLimitedKeyIndexesForModel = new Set<number>();
    const overloadKeyIndexesForModel = new Set<number>();

    const isLiteModel = /-lite(?:-|$)/i.test(model);
    const perModelTimeoutMs = isLiteModel
      ? LITE_TIMEOUT_MS
      : mode === "pass1-map"
        ? PASS1_PRIMARY_TIMEOUT_MS
        : PASS2_PRIMARY_TIMEOUT_MS;
    const supportsLowThinking =
      /^gemini-3\.(?:7|8)(?:-|$)/i.test(model) &&
      !/(?:lite|tts|image|live|native-audio|embedding)/i.test(model);

    let omitThinkingConfig = !supportsLowThinking;
    let retriedThinking400 = false;
    let lite503Retries = 0;
    let retriedLite429 = false;
    let vertexApiVersion: "v1" | "v1beta1" = "v1";
    let retriedVertexBeta404 = false;
    let aqProvider: GeminiApiProvider = resolveInitialProviderForKey(
      apiKeys[currentKeyIdx]
    );
    let triedAqProviderSwitch = false;
    let pendingProviderDiag: { entry: string; detail: string } | null = null;
    const resetPerKeyAttemptState = (keyIdx: number) => {
      vertexApiVersion = "v1";
      retriedVertexBeta404 = false;
      aqProvider = resolveInitialProviderForKey(apiKeys[keyIdx]);
      triedAqProviderSwitch = false;
      pendingProviderDiag = null;
    };
    const flushPendingProviderDiag = () => {
      if (!pendingProviderDiag) return;
      recordDiagnostic(pendingProviderDiag.entry, pendingProviderDiag.detail);
      pendingProviderDiag = null;
    };
    const maxAttempts = Math.min(48, Math.max(6, apiKeys.length * 3 + 6));

    for (let attempt = 0; attempt < maxAttempts; attempt++) {
      const remainingMs = deadlineAt - Date.now();
      if (remainingMs < 3_500) {
        flushPendingProviderDiag();
        attemptErrors.push(`${model}: Timeout`);
        lastError = "AI_TIMEOUT";
        lastStatus = 504;
        lastReason = attemptErrors.join(" | ");
        stopChain = true;
        break;
      }

      const activeApiKey = apiKeys[currentKeyIdx];
      const isAqKey = activeApiKey.startsWith("AQ.");
      const isVertexEndpoint = aqProvider === "vertex";
      const endpoint = isVertexEndpoint
        ? `https://aiplatform.googleapis.com/${vertexApiVersion}/publishers/google/models/${encodeURIComponent(
            model
          )}:generateContent?key=${encodeURIComponent(activeApiKey)}`
        : `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
            model
          )}:generateContent`;
      const requestHeaders: Record<string, string> = isVertexEndpoint
        ? { "Content-Type": "application/json" }
        : { "Content-Type": "application/json", "x-goog-api-key": activeApiKey };

      const generationConfig: Record<string, unknown> = {
        temperature: 0,
        maxOutputTokens: 8192,
        ...(!omitThinkingConfig
          ? { thinkingConfig: { thinkingLevel: "LOW" } }
          : {}),
        responseMimeType: "application/json",
        responseSchema,
      };

      const attemptTimeoutMs = Math.min(
        perModelTimeoutMs,
        Math.max(4_000, remainingMs)
      );

      try {
        const geminiRes = await fetch(endpoint, {
          method: "POST",
          headers: requestHeaders,
          signal: AbortSignal.timeout(attemptTimeoutMs),
          body: JSON.stringify({
            systemInstruction: {
              parts: [{ text: systemInstructionText }],
            },
            contents: [
              {
                role: "user",
                parts: [{ text: JSON.stringify(userPayload) }],
              },
            ],
            generationConfig,
          }),
        });

        if (!geminiRes.ok) {
          const status = geminiRes.status;
          const {
            errorStatus,
            errorMessage,
            fullErrorMessage,
            errorReason,
            errorMetadata,
            retryDelayMs,
            clientRetryAfterMs,
          } = await parseGeminiErrorBody(geminiRes, apiKeys);
          const keyLabel = apiKeys.length > 1 ? `[key#${currentKeyIdx + 1}]` : "";
          const providerTag = isVertexEndpoint ? "vertex" : "ai-studio";
          const serverFullDetail = `[${providerTag}] ${model}[key#${currentKeyIdx + 1}/${apiKeys.length}] HTTP ${status}${errorStatus ? ` status=${errorStatus}` : ""}${errorReason ? ` reason=${errorReason}` : ""}${errorMetadata ? ` meta=(${errorMetadata})` : ""}${fullErrorMessage ? ` message="${fullErrorMessage}"` : ""}`;

          if (
            isAqKey &&
            !triedAqProviderSwitch &&
            deadlineAt - Date.now() > 4_000 &&
            shouldSwitchAqProviderOnError(
              status,
              errorStatus,
              errorReason,
              errorMetadata,
              fullErrorMessage
            )
          ) {
            aqKeyProviderCache.delete(activeApiKey);
            pendingProviderDiag = {
              entry: formatConciseAttemptError(
                model,
                status,
                errorStatus,
                errorMessage,
                errorReason,
                `${keyLabel}(${providerTag})`
              ),
              detail: `${serverFullDetail} (${providerTag} -> ${isVertexEndpoint ? "ai-studio" : "vertex"})`,
            };
            triedAqProviderSwitch = true;
            aqProvider = isVertexEndpoint ? "ai-studio" : "vertex";
            vertexApiVersion = "v1";
            retriedVertexBeta404 = false;
            continue;
          }

          // Jika provider hasil switch langsung merespons 429/503/400 (bukan 401/403/404 penolakan key/endpoint),
          // artinya key memang valid di provider tersebut: simpan cache & buang diagnosis 403 endpoint awal.
          if (
            isAqKey &&
            triedAqProviderSwitch &&
            status !== 401 &&
            status !== 403 &&
            status !== 404
          ) {
            pendingProviderDiag = null;
            setCachedAqProvider(activeApiKey, aqProvider);
          }

          if (
            status === 404 &&
            isVertexEndpoint &&
            vertexApiVersion === "v1" &&
            !retriedVertexBeta404 &&
            deadlineAt - Date.now() > 4_000
          ) {
            recordDiagnostic(
              formatConciseAttemptError(
                model,
                status,
                errorStatus,
                errorMessage,
                errorReason,
                `${keyLabel}(v1)`
              ),
              `${serverFullDetail} (v1 -> v1beta1)`
            );
            retriedVertexBeta404 = true;
            vertexApiVersion = "v1beta1";
            continue;
          }

          if (
            status === 400 &&
            !omitThinkingConfig &&
            !retriedThinking400 &&
            /thinking/i.test(`${errorStatus} ${errorMessage}`) &&
            deadlineAt - Date.now() > 4_000
          ) {
            retriedThinking400 = true;
            omitThinkingConfig = true;
            continue;
          }

          if (status === 401 || status === 403 || status === 429) {
            flushPendingProviderDiag();
            const perKeyDiag = formatConciseAttemptError(
              model,
              status,
              errorStatus,
              errorMessage,
              errorReason,
              keyLabel
            );
            recordDiagnostic(perKeyDiag, serverFullDetail);

            modelFailedKeyIndexes.add(currentKeyIdx);
            if (status === 401) invalidKeyIndexes.add(currentKeyIdx);
            if (status === 429) {
              exhaustedKeyIndexes.add(currentKeyIdx);
              rateLimitedKeyIndexesForModel.add(currentKeyIdx);
            }

            const nextKeyIdx = findNextAvailableKeyIndex(
              new Set([...modelFailedKeyIndexes, ...invalidKeyIndexes]),
              apiKeys.length,
              currentKeyIdx
            );
            if (nextKeyIdx !== -1) {
              currentKeyIdx = nextKeyIdx;
              resetPerKeyAttemptState(currentKeyIdx);
              continue;
            }

            if (
              status === 429 &&
              isLiteModel &&
              overloadKeyIndexesForModel.size > 0 &&
              lite503Retries < MAX_LITE_503_RETRIES
            ) {
              const retryWaitMs = LITE_503_RETRY_DELAYS_MS[lite503Retries] ?? 2_500;
              if (deadlineAt - Date.now() > retryWaitMs + 3_700) {
                const blocked = new Set([
                  ...rateLimitedKeyIndexesForModel,
                  ...invalidKeyIndexes,
                ]);
                const retry503KeyIdx = findNextAvailableKeyIndex(
                  blocked,
                  apiKeys.length,
                  currentKeyIdx
                );
                if (retry503KeyIdx !== -1) {
                  lite503Retries++;
                  modelFailedKeyIndexes.clear();
                  for (const idx of rateLimitedKeyIndexesForModel) {
                    modelFailedKeyIndexes.add(idx);
                  }
                  currentKeyIdx = retry503KeyIdx;
                  resetPerKeyAttemptState(currentKeyIdx);
                  await new Promise((resolve) => setTimeout(resolve, retryWaitMs));
                  continue;
                }
              }
            }

            if (status === 429 && apiKeys.length === 1 && isLiteModel && !retriedLite429) {
              const waitMs = Math.min(
                5_000,
                Math.max(500, retryDelayMs ?? 4_000)
              );
              if (deadlineAt - Date.now() > waitMs + 4_000) {
                modelFailedKeyIndexes.delete(currentKeyIdx);
                exhaustedKeyIndexes.delete(currentKeyIdx);
                retriedLite429 = true;
                await new Promise((resolve) => setTimeout(resolve, waitMs));
                continue;
              }
            }

            const mostlyOverload =
              status === 429 &&
              overloadKeyIndexesForModel.size >=
                Math.max(1, rateLimitedKeyIndexesForModel.size);
            if (status === 429 && !mostlyOverload) {
              exhaustedModels.add(modelLower);
              if (clientRetryAfterMs !== undefined) {
                lastClientRetryAfterMs = Math.max(
                  lastClientRetryAfterMs ?? 0,
                  clientRetryAfterMs
                );
              }
            }
            const reportedStatus = mostlyOverload ? 503 : status;
            attemptErrors.push(
              formatConciseAttemptError(
                model,
                reportedStatus,
                errorStatus,
                errorMessage,
                errorReason
              )
            );
            lastError = "AI_UPSTREAM_ERROR";
            lastStatus = reportedStatus;
            lastReason = attemptErrors.join(" | ");

            if (status === 401 && invalidKeyIndexes.size >= apiKeys.length) {
              stopChain = true;
            }
            break;
          }

          // Pada HTTP 503: putar dulu seluruh API key yang belum dicoba untuk model ini (250ms),
          // baru lakukan backoff temporal (1500ms, 2500ms) pada -lite bila semua key sama-sama padat.
          if (status === 503) {
            modelFailedKeyIndexes.add(currentKeyIdx);
            overloadKeyIndexesForModel.add(currentKeyIdx);
            const untriedKeyIdx =
              apiKeys.length > 1
                ? findNextAvailableKeyIndex(
                    new Set([...modelFailedKeyIndexes, ...invalidKeyIndexes]),
                    apiKeys.length,
                    currentKeyIdx
                  )
                : -1;
            if (untriedKeyIdx !== -1 && deadlineAt - Date.now() > 4_000) {
              flushPendingProviderDiag();
              recordDiagnostic(
                formatConciseAttemptError(model, status, errorStatus, errorMessage, errorReason, keyLabel),
                serverFullDetail
              );
              currentKeyIdx = untriedKeyIdx;
              resetPerKeyAttemptState(currentKeyIdx);
              await new Promise((resolve) => setTimeout(resolve, 250));
              continue;
            }
            if (isLiteModel && lite503Retries < MAX_LITE_503_RETRIES) {
              const retryWaitMs = LITE_503_RETRY_DELAYS_MS[lite503Retries] ?? 2_500;
              if (deadlineAt - Date.now() > retryWaitMs + 3_700) {
                flushPendingProviderDiag();
                recordDiagnostic(
                  formatConciseAttemptError(model, status, errorStatus, errorMessage, errorReason, keyLabel),
                  serverFullDetail
                );
                lite503Retries++;
                modelFailedKeyIndexes.clear();
                for (const idx of rateLimitedKeyIndexesForModel) {
                  modelFailedKeyIndexes.add(idx);
                }
                const nextBackoffKeyIdx = findNextAvailableKeyIndex(
                  new Set([...modelFailedKeyIndexes, ...invalidKeyIndexes]),
                  apiKeys.length,
                  currentKeyIdx
                );
                if (nextBackoffKeyIdx !== -1) {
                  currentKeyIdx = nextBackoffKeyIdx;
                  resetPerKeyAttemptState(currentKeyIdx);
                }
                await new Promise((resolve) => setTimeout(resolve, retryWaitMs));
                continue;
              }
            }
          }

          flushPendingProviderDiag();
          const modelDiag = formatConciseAttemptError(
            model,
            status,
            errorStatus,
            errorMessage,
            errorReason,
            keyLabel
          );
          recordDiagnostic(modelDiag, serverFullDetail);
          attemptErrors.push(
            formatConciseAttemptError(model, status, errorStatus, errorMessage, errorReason)
          );
          lastError = "AI_UPSTREAM_ERROR";
          lastStatus = status === 503 ? 503 : 502;
          lastReason = attemptErrors.join(" | ");
          break;
        }

        pendingProviderDiag = null;
        if (isAqKey) {
          setCachedAqProvider(activeApiKey, aqProvider);
        }

        const geminiJson = (await geminiRes.json()) as {
          candidates?: Array<{
            content?: { parts?: Array<{ text?: string; thought?: boolean }> };
          }>;
        };

        const parts = geminiJson.candidates?.[0]?.content?.parts ?? [];
        const answerPart = parts.find(
          (part) => !part.thought && typeof part.text === "string"
        );
        const rawText = answerPart?.text ?? "";
        const stripped = rawText
          .trim()
          .replace(/^```(?:json)?\s*/i, "")
          .replace(/```$/i, "")
          .trim();

        if (!stripped) {
          attemptErrors.push(`${model}: 502 (respons kosong)`);
          lastError = "AI_EMPTY_RESPONSE";
          lastStatus = 502;
          lastReason = attemptErrors.join(" | ");
          if (mIdx + 1 < activeModels.length && deadlineAt - Date.now() > 4_400) {
            // Langsung coba model cadangan berikutnya
          } else {
            stopChain = true;
          }
          break;
        }

        const parsedOutput = JSON.parse(stripped);
        const fallbackOccurred = attemptErrors.length > 0 || model !== requestedModel;
        const fallbackReason =
          attemptErrors.length > 0
            ? redactApiKeys(attemptErrors.join(" | "), apiKeys)
            : undefined;

        if (mode === "pass1-map") {
          const sanitizedMap = sanitizeRawAiDocumentMap(
            parsedOutput,
            allowedIndices,
            totalParagraphCount !== undefined
              ? Math.max(0, totalParagraphCount - 1)
              : undefined
          );
          return NextResponse.json({
            documentMap: sanitizedMap,
            requestedModel,
            modelUsed: model,
            winningModel: model,
            activeKeyIndex: currentKeyIdx,
            keyCount: apiKeys.length,
            exhaustedModels: Array.from(exhaustedModels),
            batchesCompleted: 1,
            batchesTotal: 1,
            fallbackOccurred,
            ...(fallbackReason ? { fallbackReason } : {}),
            source: "ai" as const,
          });
        }

        const sanitized = sanitizeRawAiResponse(
          parsedOutput,
          allowedIndices,
          originalTextByIndex
        );

        return NextResponse.json({
          ...sanitized,
          requestedModel,
          modelUsed: model,
          winningModel: model,
          activeKeyIndex: currentKeyIdx,
          keyCount: apiKeys.length,
          exhaustedModels: Array.from(exhaustedModels),
          batchesCompleted: 1,
          batchesTotal: 1,
          fallbackOccurred,
          ...(fallbackReason ? { fallbackReason } : {}),
          source: "ai" as const,
        });
      } catch (err) {
        flushPendingProviderDiag();
        const isTimeout =
          err instanceof Error &&
          (err.name === "TimeoutError" || err.name === "AbortError");
        const isJsonErr = err instanceof SyntaxError;
        const catchEntry = isTimeout
          ? `${model}: Timeout`
          : isJsonErr
            ? `${model}: 502 (JSON invalid)`
            : `${model}: 502 (koneksi gagal)`;
        recordDiagnostic(catchEntry);
        attemptErrors.push(catchEntry);
        lastError = isTimeout ? "AI_TIMEOUT" : "AI_UPSTREAM_ERROR";
        lastStatus = isTimeout ? 504 : 502;
        lastReason = attemptErrors.join(" | ");

        if (mIdx + 1 < activeModels.length && deadlineAt - Date.now() > 4_400) {
          if (!isTimeout) {
            await new Promise((resolve) => setTimeout(resolve, 250));
          }
        } else {
          stopChain = true;
        }
        break;
      }
    }
  }

  const finalDiagSource =
    diagnosticTrace.length > attemptErrors.length ? diagnosticTrace : attemptErrors;
  const safeAttemptErrors = finalDiagSource.map((e) => redactApiKeys(e, apiKeys));
  const safeReason = redactApiKeys(
    safeAttemptErrors.length > 0
      ? summarizeConciseFallbackReasons(safeAttemptErrors, 3)
      : lastReason,
    apiKeys
  );

  return NextResponse.json(
    {
      error: lastError,
      status: lastStatus,
      reason: safeReason,
      requestedModel,
      exhaustedModels: Array.from(exhaustedModels),
      attemptErrors: safeAttemptErrors,
      batchesCompleted: 0,
      batchesTotal: 1,
      ...(lastStatus === 429 && lastClientRetryAfterMs !== undefined
        ? { retryAfterMs: lastClientRetryAfterMs }
        : {}),
    },
    { status: lastStatus }
  );
}
