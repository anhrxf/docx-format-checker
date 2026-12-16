import fs from "node:fs";
import path from "node:path";
import { NextResponse } from "next/server";
import {
  markModelCooldown,
  modelCooldownUntil,
  orderModelsWithCooldown,
  recordRateLimitAttempt,
  sanitizeContextParagraphs,
  sanitizeRawAiDocumentMap,
  sanitizeRawAiResponse,
  type AiActiveRulesSummary,
  type AiDocumentMap,
  type AiParagraphInput,
} from "@/lib/aiAnalyzerTypes";

export const maxDuration = 60;

const MAX_PARAGRAPHS = 60;
const MAX_OUTLINE_PARAGRAPHS = 60;
const MAX_VERIFY_FIX_PARAGRAPHS = 12;
const MAX_TOTAL_CHARS = 30_000;
const MAX_PARAGRAPH_CHARS = 2_000;
const MAX_SERIALIZED_BODY_CHARS = 30_000;
const RATE_LIMIT_WINDOW_MS = 60_000;
const RATE_LIMIT_MAX_REQUESTS = 120;
const MAX_TRACKED_IPS = 2_000;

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

const PASS2_SYSTEM_INSTRUCTION = `You are a high-precision academic manuscript SEMANTIC + EYD V copy editor.

SEPARATION OF CONCERNS (Code = Layout Law, AI = Semantic Brain):
- Deterministic OOXML code already handles ALL layout mechanics: margins, paper size, fonts, line spacing, alignment, mandatory chapter page breaks (BAB/DAFTAR PUSTAKA/LAMPIRAN), and Roman numeral chapter conversion (Bab 1 -> Bab I). Do NOT micromanage layout alignment or chapter page breaks.
- Focus 100% of your reasoning on high-value SEMANTIC judgment within the target "paragraphs" batch.

INPUT STRUCTURE:
- "paragraphs": target batch to audit (each item has "index", "text", "localRole", "styleId", "styleName", "isBold", "isCentered", "prevHasPageBreak", "hasSectPr", "isLandscape", "inTable", "hasProtectedMedia").
- Optional read-only "contextBefore" (up to 2 preceding lines) and "contextAfter" (up to 2 following lines): use ONLY to understand continuity (e.g., whether an opening line continues prose, follows a caption, or starts an unnumbered subheading). NEVER emit "paragraphDecisions" or "editorialWarnings" for indices in "contextBefore" or "contextAfter".
- Optional global "documentMap" from Pass 1 (coverRange, frontMatterRange, tocRange, bab1StartIndex, bibliographyHeadingIndex, appendixHeadingIndex, chapterIndices) and "activeRules".

Return STRICT JSON matching the schema.

CORE SEMANTIC RULES:
1. SPARSE OUTPUT (MANDATORY):
   - ONLY emit an entry in "paragraphDecisions" for target paragraphs inside "paragraphs" that genuinely require at least one semantic action:
     a) Role reclassification when the true role differs from "localRole" (e.g., an unnumbered standalone subheading misread as "body", a sentence misread as a heading, or trailing cover/front-matter clarification).
     b) Verified contextual copy-edit / typo patch ("textPatches": [{ find, replace, reason }]).
     c) Unambiguous foreign terms ("italicTerms") or false-positive homonym/proper-noun suppression ("excludeTerms").
   - SKIP clean, normal paragraphs completely whose "localRole" is accurate and have no typos, "italicTerms", or "excludeTerms".
   - Returning "paragraphDecisions": [] for a clean batch is VALID and EXPECTED.
2. "documentLanguage" & FOREIGN-TERM / EYD V RULES:
   - "en": Predominantly English manuscript -> NEVER italicize ordinary English technical words; ONLY allow standard Latin expressions ("et al.", "in situ", "in vitro", "a priori", "ad hoc") in "italicTerms".
   - "id" or "mixed": Indonesian dominant body -> italicize genuine unassimilated foreign terms/phrases as single full phrases (never split phrases or drop trailing words). Keep captions clean unless an explicit foreign technical term is intended.
   - KBBI SAFELIST & 2-LETTER TOKENS: NEVER italicize standard Indonesian/KBBI words ("prototipe", "autentikasi", "otorisasi", "antarmuka", "navigasi", "spesifikasi", "rekapitulasi", "kardinalitas", "entitas", "atribut", "relasi", "skenario", "aktor", "notasi", "diagram", "usabilitas", "dasbor", "tautan", "peramban", "peladen", "galat", "kueri", "gawai", "luring", "unduh", "unggah", "situs", "beranda", "pemasok", "opname", "staf"), KBBI+acronym pairs ("format CDR", "sistem CNC", "file PDF"), bare 2-letter tokens ("id", "ui", "ux", "no", "di", "ke"), proper nouns/brands/institutions ("detectedProperNouns"), ALL-CAPS acronyms, URLs, filenames, or citation author names (only "et al.").
   - HOMONYM DISAMBIGUATION: Put Indonesian homonyms in "excludeTerms" when used in Indonesian sense (e.g., "modal usaha" -> excludeTerms: ["modal"] vs "modal dialog" -> italicTerms: ["modal dialog"]).
   - Skip italicizing inside cover, approval/signature sheets, declarations, motto, preface, TOC, and bibliography lists (except "et al.").
3. VERIFIED CONTEXTUAL "textPatches" RULES:
   - Fix unambiguous typos, duplicated syllables, broken prefixes, or mechanical spacing errors in the paragraph's own language (never translate). Keep "find" exact and concise (<= 6 words); never paraphrase or rewrite clean prose.
   - NEVER touch code/SQL blocks, equations, table headers, academic citations or publication years, numbers, URLs, snake_case/camelCase identifiers, ellipsis ("..."), relative paths ("../"), or technical notations ("0..N", "1..N", "1:N", "PK/FK").
   - Inside the bibliography zone (after bibliographyHeadingIndex and before Lampiran/Appendix), NEVER promote category sub-labels into "heading1".
4. "editorialWarnings":
   - Flag high-signal "draft_note" ("TODO", "FIXME", "CATATAN:", "WIP"; add suggestedAction: "delete_paragraph" if entire line is a note), unfilled "placeholder" ("[Sisipkan...]", "202X", "XXX"), unpatched "typo" (with replacementText if safe), or cross-section "consistency" mismatches. Keep "snippet" exact (<= 100 chars).

FEW-SHOT EXAMPLES:
- Example 1 (Sparse skip + contextual Indonesian duplicate-syllable typos):
  paragraphs: [{ index: 14, text: "Sistem melakukan pencatatan ncatatan harian pada proses ses 4.0.", localRole: "body" }, { index: 15, text: "Pengujian berjalan sesuai prosedur standar kampus.", localRole: "body" }]
  -> paragraphDecisions: [{ index: 14, textPatches: [{ find: "pencatatan ncatatan", replace: "pencatatan", reason: "Hapus suku kata ganda" }, { find: "proses ses 4.0", replace: "proses 4.0", reason: "Perbaiki fragmen kata ganda" }] }]
- Example 2 (Homonym disambiguation + KBBI safelist + Proper noun):
  paragraphs: [{ index: 20, text: "Prototipe autentikasi PT Nusantara Smart Logistics mengelola modal usaha dan komponen modal dialog melalui diagram alir.", localRole: "body" }]
  -> detectedProperNouns: ["PT Nusantara Smart Logistics"], paragraphDecisions: [{ index: 20, italicTerms: ["modal dialog"], excludeTerms: ["modal"] }]
- Example 3 (Code/notation/citation immunity + English article):
  paragraphs: [{ index: 31, text: "Relasi 1:N (PK/FK) pada query SELECT * FROM tabel merujuk Smith et al. (2022) untuk evaluasi algortihm in situ.", localRole: "body" }]
  -> documentLanguage: "en", paragraphDecisions: [{ index: 31, textPatches: [{ find: "algortihm", replace: "algorithm", reason: "Fix English spelling" }], italicTerms: ["et al.", "in situ"] }]
- Example 4 (Context continuity + Sparse role reclassification + Draft note warning):
  contextBefore: [{ index: 8, text: "Tabel 2.1 Ringkasan Kinerja", localRole: "caption" }]
  paragraphs: [{ index: 9, text: "Analisis Kinerja Modul", localRole: "body", isBold: true }, { index: 10, text: "TODO: lengkapi [Sisipkan tahun] sebelum sidang.", localRole: "body" }]
  -> paragraphDecisions: [{ index: 9, role: "heading2" }], editorialWarnings: [{ index: 10, category: "draft_note", snippet: "TODO: lengkapi [Sisipkan tahun]", issue: "Catatan draf dan placeholder belum diselesaikan", suggestedAction: "delete_paragraph" }]`;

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
        required: ["index"],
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

type GeminiApiTier = "free" | "paid";

const VALID_GEMINI_MODEL_RE = /^gemini-[\w.-]{3,60}$/i;
const FREE_STRUCTURAL_FALLBACK_CHAIN = [
  "gemini-3.7-flash",
  "gemini-3.5-flash-lite",
] as const;
const FREE_BATCH_FALLBACK_CHAIN = [
  "gemini-3.5-flash-lite",
  "gemini-3.7-flash",
] as const;
const PAID_STRUCTURAL_FALLBACK_CHAIN = [
  "gemini-3.8-pro",
  "gemini-3.7-flash",
  "gemini-3.8-flash",
] as const;
const PAID_BATCH_FALLBACK_CHAIN = [
  "gemini-3.7-flash",
  "gemini-3.8-flash",
  "gemini-3.5-flash-lite",
] as const;

const VERIFY_FIX_SYSTEM_INSTRUCTION = `You are a senior academic SEMANTIC + EYD V verifier performing a focused micro-pass on up to 12 suspect paragraphs remaining after Pass 2.

INPUT STRUCTURE:
- "paragraphs": up to 12 suspect paragraphs ("index", "text", "localRole", optional "neighborBefore"/"neighborAfter" 1-line neighbor context, optional "issueHint").
- NEVER emit "paragraphDecisions" or "editorialWarnings" for neighbor context or indices outside "paragraphs".

FOCUSED VERIFICATION TASKS:
1. UNRESOLVED FOREIGN-ITALIC / PARTIAL-ITALIC AMBIGUITY:
   - If a foreign title/phrase was partially italicized (e.g., upright "General" next to italic "Manager"), either emit the complete phrase in "italicTerms" (["General Manager"]) OR add the entity/title to "detectedProperNouns" / "excludeTerms" if it is a proper noun, job title, or Indonesian institutional name.
   - Mark genuine unitalicized foreign technical terms/phrases in Indonesian sentences in "italicTerms", while NEVER italicizing KBBI safelist words ("prototipe", "autentikasi", "antarmuka", "navigasi", "spesifikasi", "entitas", "atribut", "relasi", "diagram", etc.), bare 2-letter tokens ("id", "ui", "ux", "no", "di", "ke"), proper nouns, ALL-CAPS acronyms, URLs, filenames, or code identifiers.
2. SUSPICIOUS UNNUMBERED SHORT LINES:
   - Use "neighborBefore"/"neighborAfter" to confirm whether a short standalone bold line is an unnumbered subheading ("heading2"/"heading3") or body/caption text.
3. SUBTLE REMAINING TYPOS:
   - Emit safe literal "textPatches" ({ find, replace, reason }) for clear typos without altering SQL/code, numbers, citations, or technical notations ("0..N", "1:N", "PK/FK").

Return STRICT JSON matching the schema with SPARSE "paragraphDecisions" ONLY for target indices requiring changes (empty [] if all are false positives).`;
const TOTAL_SERVER_BUDGET_MS = 56_000;
const PASS1_TIMEOUT_MS = 32_000;
const PASS2_TIMEOUT_MS = 20_000;
const PASS2_FREE_FLASH_TIMEOUT_MS = 12_000;
const VERIFY_FIX_TIMEOUT_MS = 28_000;
const LITE_TIMEOUT_MS = 18_000;
const MAX_KEY_ROTATIONS_PER_MODEL = 3;

function sanitizeApiKeyToken(value: string): string {
  return value.trim().replace(/^["']+|["']+$/g, "").trim();
}

type GeminiApiProvider = "vertex" | "ai-studio";
const MAX_AQ_PROVIDER_CACHE = 128;
const aqKeyProviderCache = new Map<string, GeminiApiProvider>();
let vertexCircuitBroken = false;

function isVertexEnabledForEnv(): boolean {
  return (
    !vertexCircuitBroken &&
    (process.env.GEMINI_USE_VERTEX ?? "").trim().toLowerCase() === "true"
  );
}

function resolveInitialProviderForKey(apiKey: string): GeminiApiProvider {
  if (!apiKey.startsWith("AQ.") || !isVertexEnabledForEnv()) {
    return "ai-studio";
  }
  return aqKeyProviderCache.get(apiKey) ?? "vertex";
}

function setCachedAqProvider(apiKey: string, provider: GeminiApiProvider): void {
  if (!apiKey.startsWith("AQ.")) return;
  if (provider === "vertex" && !isVertexEnabledForEnv()) return;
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

function isVertexForbiddenError(
  status: number,
  errorStatus: string,
  errorReason: string,
  errorMetadata: string,
  fullErrorMessage: string
): boolean {
  if (status !== 403) return false;
  const combined = `${errorStatus} ${errorReason} ${errorMetadata} ${fullErrorMessage}`;
  return /SERVICE_DISABLED|PERMISSION_DENIED|BILLING_DISABLED|API_KEY_SERVICE_BLOCKED|has not been used in project|is disabled/i.test(
    combined
  );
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
      "GEMINI_API_TIER",
      "GEMINI_STRUCTURAL_MODEL",
      "GEMINI_BATCH_MODEL",
      "GEMINI_USE_VERTEX",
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

function resolveGeminiApiTier(): GeminiApiTier {
  const raw = (process.env.GEMINI_API_TIER ?? "").trim().toLowerCase();
  return raw === "paid" ? "paid" : "free";
}

function resolveOptionalEnvModel(
  envKey: "GEMINI_STRUCTURAL_MODEL" | "GEMINI_BATCH_MODEL"
): string {
  const raw = (process.env[envKey] ?? "").trim();
  return VALID_GEMINI_MODEL_RE.test(raw) ? raw : "";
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
  return recordRateLimitAttempt(
    ipRequestLog,
    ip,
    Date.now(),
    RATE_LIMIT_WINDOW_MS,
    RATE_LIMIT_MAX_REQUESTS,
    MAX_TRACKED_IPS
  );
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
  maxItemChars: number,
  oversizeStatus: 400 | 413 = 400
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
      status: oversizeStatus,
      error: "TOO_MANY_PARAGRAPHS",
      reason: `Jumlah paragraf melebihi batas (${oversizeStatus})`,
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
        status: 400,
        error: "PAYLOAD_TOO_LARGE",
        reason: "Total karakter melebihi batas 30.000 karakter (400)",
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
      ...(typeof rec.neighborBefore === "string" && rec.neighborBefore.trim()
        ? { neighborBefore: rec.neighborBefore.replace(/\s+/g, " ").trim().slice(0, 180) }
        : {}),
      ...(typeof rec.neighborAfter === "string" && rec.neighborAfter.trim()
        ? { neighborAfter: rec.neighborAfter.replace(/\s+/g, " ").trim().slice(0, 180) }
        : {}),
      ...(typeof rec.issueHint === "string" && rec.issueHint.trim()
        ? { issueHint: rec.issueHint.replace(/\s+/g, " ").trim().slice(0, 120) }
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

  if (rawBody.length > MAX_SERIALIZED_BODY_CHARS) {
    return NextResponse.json(
      {
        error: "PAYLOAD_TOO_LARGE",
        reason: "Ukuran payload serial melebihi batas 30.000 karakter (400)",
      },
      { status: 400 }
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
  const mode: "pass1-map" | "pass2-audit" | "verify-fix" =
    rawMode === "pass1-map" || rawMode === "pass1"
      ? "pass1-map"
      : rawMode === "verify-fix"
        ? "verify-fix"
        : "pass2-audit";
  const rawInputList =
    mode === "pass1-map"
      ? bodyObj.outline ?? bodyObj.paragraphs
      : bodyObj.paragraphs;

  // Enforce billing/serverless per-request guardrails before checking API key
  if (Array.isArray(rawInputList)) {
    if (rawInputList.length > MAX_PARAGRAPHS) {
      return NextResponse.json(
        {
          error: "TOO_MANY_PARAGRAPHS",
          reason: "Jumlah paragraf melebihi batas maksimal 60 (400)",
        },
        { status: 400 }
      );
    }
    if (mode === "verify-fix" && rawInputList.length > MAX_VERIFY_FIX_PARAGRAPHS) {
      return NextResponse.json(
        { error: "TOO_MANY_PARAGRAPHS", reason: "Jumlah paragraf verify-fix melebihi batas (413)" },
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
        { error: "PAYLOAD_TOO_LARGE", reason: "Total karakter melebihi batas (400)" },
        { status: 400 }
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
    mode === "pass1-map"
      ? MAX_OUTLINE_PARAGRAPHS
      : mode === "verify-fix"
        ? MAX_VERIFY_FIX_PARAGRAPHS
        : MAX_PARAGRAPHS,
    MAX_PARAGRAPH_CHARS,
    mode === "verify-fix" ? 413 : 400
  );
  if (!parsedInput.ok) {
    return NextResponse.json(
      { error: parsedInput.error, reason: parsedInput.reason },
      { status: parsedInput.status }
    );
  }

  const { paragraphs, allowedIndices, originalTextByIndex } = parsedInput;
  const contextBefore =
    mode === "pass2-audit"
      ? sanitizeContextParagraphs(bodyObj.contextBefore, allowedIndices, 2, 200)
      : mode === "verify-fix"
        ? sanitizeContextParagraphs(bodyObj.contextBefore, allowedIndices, 1, 180)
        : [];
  const contextAfter =
    mode === "pass2-audit"
      ? sanitizeContextParagraphs(bodyObj.contextAfter, allowedIndices, 2, 200)
      : mode === "verify-fix"
        ? sanitizeContextParagraphs(bodyObj.contextAfter, allowedIndices, 1, 180)
        : [];
  const activeRules = sanitizeActiveRules(bodyObj.activeRules);
  const totalParagraphCount =
    typeof bodyObj.totalParagraphCount === "number" &&
    Number.isInteger(bodyObj.totalParagraphCount) &&
    bodyObj.totalParagraphCount > 0
      ? bodyObj.totalParagraphCount
      : undefined;

  const tier = resolveGeminiApiTier();
  const structuralOverride = resolveOptionalEnvModel("GEMINI_STRUCTURAL_MODEL");
  const batchOverride = resolveOptionalEnvModel("GEMINI_BATCH_MODEL");
  const preferredModel =
    typeof bodyObj.preferredModel === "string" &&
    VALID_GEMINI_MODEL_RE.test(bodyObj.preferredModel.trim())
      ? bodyObj.preferredModel.trim()
      : "";
  const isStructuralMode = mode === "pass1-map" || mode === "verify-fix";
  const modelChain =
    tier === "paid"
      ? isStructuralMode
        ? dedupeModelChain([
            preferredModel,
            structuralOverride || "gemini-3.8-pro",
            ...PAID_STRUCTURAL_FALLBACK_CHAIN,
          ])
        : dedupeModelChain([
            preferredModel,
            batchOverride,
            ...PAID_BATCH_FALLBACK_CHAIN,
          ])
      : isStructuralMode
        ? dedupeModelChain([
            preferredModel,
            structuralOverride,
            ...FREE_STRUCTURAL_FALLBACK_CHAIN,
          ])
        : dedupeModelChain([
            preferredModel,
            batchOverride,
            ...FREE_BATCH_FALLBACK_CHAIN,
          ]);
  const requestedModel = modelChain[0];

  if (paragraphs.length === 0) {
    if (mode === "pass1-map") {
      return NextResponse.json({
        documentMap: sanitizeRawAiDocumentMap({}),
        tier,
        requestedModel,
        modelUsed: requestedModel,
        winningModel: requestedModel,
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
      tier,
      requestedModel,
      modelUsed: requestedModel,
      winningModel: requestedModel,
      batchesCompleted: 1,
      batchesTotal: 1,
      fallbackOccurred: false,
      source: "ai" as const,
    });
  }

  const documentMap: AiDocumentMap | undefined =
    (mode === "pass2-audit" || mode === "verify-fix") &&
    bodyObj.documentMap &&
    typeof bodyObj.documentMap === "object"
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

  const { ordered: cooledOrderedChain, cooled: cooledModels } =
    orderModelsWithCooldown(modelCooldownUntil, modelChain);
  const cooledSetLower = new Set(cooledModels.map((m) => m.toLowerCase()));
  const unexhaustedModels = cooledOrderedChain.filter(
    (m) => !exhaustedModels.has(m.toLowerCase())
  );
  const skipCooledFlash37OnFreePass2 =
    tier === "free" &&
    mode === "pass2-audit" &&
    cooledSetLower.has("gemini-3.7-flash");
  const filteredPass2Models = skipCooledFlash37OnFreePass2
    ? unexhaustedModels.filter((m) => m.toLowerCase() !== "gemini-3.7-flash")
    : unexhaustedModels;
  const activeModels =
    filteredPass2Models.length > 0 ? filteredPass2Models : unexhaustedModels;
  const skippedFlash37DueToCooldown =
    skipCooledFlash37OnFreePass2 &&
    filteredPass2Models.length < unexhaustedModels.length &&
    filteredPass2Models.length > 0;
  if (cooledModels.length > 0) {
    console.warn(
      `[ai-analyze] Cooldown active mode=${mode} demoted=[${cooledModels.join(",")}]${skippedFlash37DueToCooldown ? " skipped=[gemini-3.7-flash]" : ""} chain=[${activeModels.join(" -> ")}]`
    );
  }
  let liteEncountered503 = false;
  if (activeModels.length === 0) {
    const quotaReason = modelChain
      .map((m) => `${m}: 429 (kuota)`)
      .join(" | ");
    return NextResponse.json(
      {
        error: "AI_UPSTREAM_ERROR",
        status: 429,
        reason: quotaReason,
        tier,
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
    mode === "pass1-map"
      ? PASS1_SYSTEM_INSTRUCTION
      : mode === "verify-fix"
        ? VERIFY_FIX_SYSTEM_INSTRUCTION
        : PASS2_SYSTEM_INSTRUCTION;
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
          ...(contextBefore.length > 0 ? { contextBefore } : {}),
          paragraphs,
          ...(contextAfter.length > 0 ? { contextAfter } : {}),
          ...(documentMap ? { documentMap } : {}),
          ...(activeRules ? { activeRules } : {}),
        };

  const routeStartedAt = Date.now();
  const deadlineAt = routeStartedAt + TOTAL_SERVER_BUDGET_MS;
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
  const invalidKeyIndexes = new Set<number>();
  const attemptedModelsInRequest = new Set<string>();
  let currentKeyIdx = initialKeyIdx;

  const buildAttemptTarget = (
    modelName: string,
    apiKey: string,
    provider: GeminiApiProvider,
    apiVersion: "v1" | "v1beta1"
  ) => {
    const isVertexEndpoint = provider === "vertex";
    const endpoint = isVertexEndpoint
      ? `https://aiplatform.googleapis.com/${apiVersion}/publishers/google/models/${encodeURIComponent(
          modelName
        )}:generateContent?key=${encodeURIComponent(apiKey)}`
      : `https://generativelanguage.googleapis.com/v1beta/models/${encodeURIComponent(
          modelName
        )}:generateContent`;
    const requestHeaders: Record<string, string> = isVertexEndpoint
      ? { "Content-Type": "application/json" }
      : { "Content-Type": "application/json", "x-goog-api-key": apiKey };
    return {
      isVertexEndpoint,
      providerTag: isVertexEndpoint ? "vertex" : "ai-studio",
      endpoint,
      requestHeaders,
    };
  };

  const fetchGeminiRequest = (
    endpoint: string,
    requestHeaders: Record<string, string>,
    timeoutMs: number,
    thinkingConfig: Record<string, unknown> | undefined
  ) =>
    fetch(endpoint, {
      method: "POST",
      headers: requestHeaders,
      signal: AbortSignal.timeout(timeoutMs),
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
        generationConfig: {
          temperature: 0,
          maxOutputTokens: 8192,
          ...(thinkingConfig ? { thinkingConfig } : {}),
          responseMimeType: "application/json",
          responseSchema,
        },
      }),
    });

  const buildGeminiSuccessResponse = async (
    geminiRes: Response,
    modelName: string,
    attemptStartedAt: number
  ) => {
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
      return null;
    }

    const parsedOutput = JSON.parse(stripped);
    const fallbackOccurred = attemptErrors.length > 0 || modelName !== requestedModel;
    const fallbackReason =
      attemptErrors.length > 0
        ? redactApiKeys(attemptErrors.join(" | "), apiKeys)
        : undefined;
    if (fallbackOccurred) {
      console.warn(
        redactApiKeys(
          `[ai-analyze] Fallback succeeded mode=${mode} requested=${requestedModel} modelUsed=${modelName} elapsed=${Date.now() - attemptStartedAt}ms total=${Date.now() - routeStartedAt}ms${fallbackReason ? ` reason="${fallbackReason}"` : ""}`,
          apiKeys
        )
      );
    }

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
        tier,
        requestedModel,
        modelUsed: modelName,
        winningModel: modelName,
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
      tier,
      requestedModel,
      modelUsed: modelName,
      winningModel: modelName,
      activeKeyIndex: currentKeyIdx,
      keyCount: apiKeys.length,
      exhaustedModels: Array.from(exhaustedModels),
      batchesCompleted: 1,
      batchesTotal: 1,
      fallbackOccurred,
      ...(fallbackReason ? { fallbackReason } : {}),
      source: "ai" as const,
    });
  };

  for (let mIdx = 0; mIdx < activeModels.length && !stopChain; mIdx++) {
    const model = activeModels[mIdx];
    const modelLower = model.toLowerCase();
    if (
      exhaustedModels.has(modelLower) ||
      attemptedModelsInRequest.has(modelLower)
    ) {
      continue;
    }
    attemptedModelsInRequest.add(modelLower);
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
    const remainingFallbackModels = activeModels.length - 1 - mIdx;
    const fallbackReserveMs =
      remainingFallbackModels > 0
        ? Math.min(10_000, remainingFallbackModels * 5_000)
        : 0;

    const isProModel = /-pro(?:-|$)/i.test(model);
    const isLiteModel = /-lite(?:-|$)/i.test(model);
    const isGemini37 = /^gemini-3\.7(?:-|$)/i.test(model);
    const perModelTimeoutMs = isLiteModel
      ? LITE_TIMEOUT_MS
      : mode === "pass1-map"
        ? PASS1_TIMEOUT_MS
        : mode === "verify-fix"
          ? VERIFY_FIX_TIMEOUT_MS
          : tier === "free" && isGemini37
            ? PASS2_FREE_FLASH_TIMEOUT_MS
            : PASS2_TIMEOUT_MS;
    const isThinkingCapable =
      /^gemini-3\.(?:7|8)(?:-|$)/i.test(model) &&
      !/(?:lite|tts|image|live|native-audio|embedding)/i.test(model);
    const thinkingConfigsToTry: Array<Record<string, unknown> | undefined> =
      !isThinkingCapable
        ? [undefined]
        : isGemini37 && !isProModel
          ? mode === "pass2-audit"
            ? [{ thinkingBudget: 0 }, { thinkingLevel: "MINIMAL" }, undefined]
            : [{ thinkingBudget: 512 }, { thinkingLevel: "LOW" }, undefined]
          : mode === "pass2-audit" && !isProModel
            ? [{ thinkingLevel: "MINIMAL" }, undefined]
            : [{ thinkingLevel: "LOW" }, undefined];

    let thinkingStepIdx = 0;
    let keyRotationsUsed = 0;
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
    const maxAttempts = Math.min(16, Math.max(4, MAX_KEY_ROTATIONS_PER_MODEL + 4));

    for (let attempt = 0; attempt < maxAttempts; attempt++) {
      const remainingMs = deadlineAt - Date.now();
      const minRequiredMs = remainingFallbackModels === 0 ? 2_500 : 3_500;
      if (remainingMs < minRequiredMs) {
        flushPendingProviderDiag();
        markModelCooldown(modelCooldownUntil, model);
        const timeoutEntry = `${model}: Timeout`;
        attemptErrors.push(timeoutEntry);
        recordDiagnostic(timeoutEntry);
        lastError = "AI_TIMEOUT";
        lastStatus = 504;
        lastReason = attemptErrors.join(" | ");
        console.warn(
          `[ai-analyze] Budget exhausted on ${model} mode=${mode} remaining=${remainingMs}ms elapsed=${Date.now() - routeStartedAt}ms`
        );
        if (remainingFallbackModels === 0 || remainingMs < 2_500) {
          stopChain = true;
        }
        break;
      }

      const activeApiKey = apiKeys[currentKeyIdx];
      const isAqKey = activeApiKey.startsWith("AQ.");
      const { isVertexEndpoint, providerTag, endpoint, requestHeaders } =
        buildAttemptTarget(model, activeApiKey, aqProvider, vertexApiVersion);

      const activeThinkingConfig = thinkingConfigsToTry[thinkingStepIdx];

      const budgetForCurrentModelMs =
        remainingFallbackModels > 0
          ? Math.max(4_000, remainingMs - fallbackReserveMs)
          : Math.max(2_500, remainingMs);
      const attemptTimeoutMs = Math.min(
        perModelTimeoutMs,
        budgetForCurrentModelMs
      );
      const attemptStartedAt = Date.now();

      try {
        const geminiRes = await fetchGeminiRequest(
          endpoint,
          requestHeaders,
          attemptTimeoutMs,
          activeThinkingConfig
        );

        if (!geminiRes.ok) {
          const attemptElapsedMs = Date.now() - attemptStartedAt;
          const totalElapsedMs = Date.now() - routeStartedAt;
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
          const serverFullDetail = `[${providerTag}] ${model}[key#${currentKeyIdx + 1}/${apiKeys.length}] HTTP ${status}${errorStatus ? ` status=${errorStatus}` : ""}${errorReason ? ` reason=${errorReason}` : ""}${errorMetadata ? ` meta=(${errorMetadata})` : ""}${fullErrorMessage ? ` message="${fullErrorMessage}"` : ""} elapsed=${attemptElapsedMs}ms`;

          const vertexForbidden =
            isVertexEndpoint &&
            isVertexForbiddenError(
              status,
              errorStatus,
              errorReason,
              errorMetadata,
              fullErrorMessage
            );
          if (vertexForbidden) {
            vertexCircuitBroken = true;
            for (const [cachedKey, cachedProv] of aqKeyProviderCache.entries()) {
              if (cachedProv === "vertex") aqKeyProviderCache.delete(cachedKey);
            }
            console.warn(
              redactApiKeys(
                `[ai-analyze] Vertex circuit breaker tripped: ${model}${keyLabel} HTTP ${status} (${errorReason || errorStatus || "PERMISSION_DENIED"}) elapsed=${attemptElapsedMs}ms -> permanently disabled for process lifetime`,
                apiKeys
              )
            );
          }

          if (
            isAqKey &&
            !triedAqProviderSwitch &&
            deadlineAt - Date.now() > 4_000 &&
            (isVertexEndpoint
              ? vertexForbidden ||
                shouldSwitchAqProviderOnError(
                  status,
                  errorStatus,
                  errorReason,
                  errorMetadata,
                  fullErrorMessage
                )
              : isVertexEnabledForEnv() &&
                shouldSwitchAqProviderOnError(
                  status,
                  errorStatus,
                  errorReason,
                  errorMetadata,
                  fullErrorMessage
                ))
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
            thinkingStepIdx + 1 < thinkingConfigsToTry.length &&
            /thinking/i.test(`${errorStatus} ${errorMessage} ${fullErrorMessage}`) &&
            deadlineAt - Date.now() > 4_000
          ) {
            const prevCfg = JSON.stringify(thinkingConfigsToTry[thinkingStepIdx]);
            thinkingStepIdx++;
            const nextCfg = thinkingConfigsToTry[thinkingStepIdx];
            console.warn(
              redactApiKeys(
                `[ai-analyze] [${providerTag}] ${model}${keyLabel} mode=${mode} HTTP 400 thinking unsupported (${prevCfg}) elapsed=${attemptElapsedMs}ms -> retrying same model with ${nextCfg ? JSON.stringify(nextCfg) : "no thinkingConfig"}`,
                apiKeys
              )
            );
            continue;
          }

          // Error per-key (401/403/429): rotasi maksimal MAX_KEY_ROTATIONS_PER_MODEL (3) key pada model yang sama,
          // lalu segera lanjut ke model berikutnya agar fallback safety-net tetap punya cukup waktu.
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

            const canRotateKey =
              keyRotationsUsed < MAX_KEY_ROTATIONS_PER_MODEL &&
              (remainingFallbackModels === 0 ||
                deadlineAt - Date.now() > fallbackReserveMs + 2_500);
            const nextKeyIdx = canRotateKey
              ? findNextAvailableKeyIndex(
                  new Set([...modelFailedKeyIndexes, ...invalidKeyIndexes]),
                  apiKeys.length,
                  currentKeyIdx
                )
              : -1;
            if (nextKeyIdx !== -1) {
              keyRotationsUsed++;
              currentKeyIdx = nextKeyIdx;
              resetPerKeyAttemptState(currentKeyIdx);
              continue;
            }

            if (
              status === 429 &&
              apiKeys.length === 1 &&
              isLiteModel &&
              !retriedLite429 &&
              (mIdx + 1 >= activeModels.length ||
                (retryDelayMs !== undefined && retryDelayMs <= 1_000))
            ) {
              const waitMs = Math.min(
                5_000,
                Math.max(500, retryDelayMs ?? 4_000)
              );
              if (deadlineAt - Date.now() > waitMs + fallbackReserveMs + 2_500) {
                modelFailedKeyIndexes.delete(currentKeyIdx);
                retriedLite429 = true;
                await new Promise((resolve) => setTimeout(resolve, waitMs));
                continue;
              }
            }

            // Mulai model berikutnya pada key yang belum gagal di model ini (jika tersedia)
            const nextModelStartKey = findNextAvailableKeyIndex(
              new Set([...modelFailedKeyIndexes, ...invalidKeyIndexes]),
              apiKeys.length,
              currentKeyIdx
            );
            if (nextModelStartKey !== -1) {
              currentKeyIdx = nextModelStartKey;
            }

            if (status === 429) {
              exhaustedModels.add(modelLower);
              if (clientRetryAfterMs !== undefined) {
                lastClientRetryAfterMs = Math.max(
                  lastClientRetryAfterMs ?? 0,
                  clientRetryAfterMs
                );
              }
            }
            const fallbackReasonStr = formatConciseAttemptError(
              model,
              status,
              errorStatus,
              errorMessage,
              errorReason
            );
            attemptErrors.push(fallbackReasonStr);
            lastError = "AI_UPSTREAM_ERROR";
            lastStatus = status;
            lastReason = attemptErrors.join(" | ");

            if (status === 401 && invalidKeyIndexes.size >= apiKeys.length) {
              stopChain = true;
            } else if (mIdx + 1 < activeModels.length) {
              console.warn(
                redactApiKeys(
                  `[ai-analyze] Fallback mode=${mode} ${model} -> ${activeModels[mIdx + 1]} reason="${fallbackReasonStr}" elapsed=${attemptElapsedMs}ms total=${totalElapsedMs}ms`,
                  apiKeys
                )
              );
            }
            break;
          }

          // Error level-model (503/500/502/504/404/400): JANGAN rotasi key pada model yang sama!
          // Segera keluar dari loop model ini, tandai cooldown bila 503/504, dan pindah ke model berikutnya.
          flushPendingProviderDiag();
          if (isLiteModel && status === 503) {
            liteEncountered503 = true;
          }
          if (status === 503 || status === 504) {
            markModelCooldown(modelCooldownUntil, model);
          }
          const modelDiag = formatConciseAttemptError(
            model,
            status,
            errorStatus,
            errorMessage,
            errorReason,
            keyLabel
          );
          recordDiagnostic(modelDiag, serverFullDetail);
          const modelAttemptSummary = formatConciseAttemptError(
            model,
            status,
            errorStatus,
            errorMessage,
            errorReason
          );
          attemptErrors.push(modelAttemptSummary);
          lastError = "AI_UPSTREAM_ERROR";
          lastStatus = status === 503 ? 503 : status === 504 ? 504 : 502;
          lastReason = attemptErrors.join(" | ");
          if (mIdx + 1 < activeModels.length) {
            console.warn(
              redactApiKeys(
                `[ai-analyze] Fallback mode=${mode} ${model} -> ${activeModels[mIdx + 1]} reason="${modelAttemptSummary}" elapsed=${attemptElapsedMs}ms total=${totalElapsedMs}ms`,
                apiKeys
              )
            );
          }
          break;
        }

        pendingProviderDiag = null;
        modelCooldownUntil.delete(modelLower);
        if (isAqKey) {
          setCachedAqProvider(activeApiKey, aqProvider);
        }

        const successResponse = await buildGeminiSuccessResponse(
          geminiRes,
          model,
          attemptStartedAt
        );
        if (!successResponse) {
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
        return successResponse;
      } catch (err) {
        const attemptElapsedMs = Date.now() - attemptStartedAt;
        const totalElapsedMs = Date.now() - routeStartedAt;
        flushPendingProviderDiag();
        const isTimeout =
          err instanceof Error &&
          (err.name === "TimeoutError" || err.name === "AbortError");
        const isJsonErr = err instanceof SyntaxError;
        if (isTimeout) {
          markModelCooldown(modelCooldownUntil, model);
        }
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

        if (mIdx + 1 < activeModels.length && deadlineAt - Date.now() >= 2_500) {
          console.warn(
            redactApiKeys(
              `[ai-analyze] ${isTimeout ? "Timeout" : "Attempt error"} mode=${mode} ${model} -> ${activeModels[mIdx + 1]} reason="${catchEntry}" elapsed=${attemptElapsedMs}ms total=${totalElapsedMs}ms`,
              apiKeys
            )
          );
          if (!isTimeout) {
            await new Promise((resolve) => setTimeout(resolve, 250));
          }
        } else {
          console.warn(
            redactApiKeys(
              `[ai-analyze] ${isTimeout ? "Timeout" : "Attempt error"} mode=${mode} ${model} (chain stopped) reason="${catchEntry}" elapsed=${attemptElapsedMs}ms total=${totalElapsedMs}ms`,
              apiKeys
            )
          );
          stopChain = true;
        }
        break;
      }
    }
  }

  // Brief backoff retry on transient 503 spikes on lite model
  const all503RetryModel = "gemini-3.5-flash-lite";
  const allowLiteRetryAfterFlashTimeout =
    tier === "free" &&
    mode === "pass2-audit" &&
    lastStatus === 504 &&
    liteEncountered503;
  const shouldRetryLite503 =
    !exhaustedModels.has(all503RetryModel) &&
    invalidKeyIndexes.size < apiKeys.length &&
    ((lastStatus === 503 && !stopChain) || allowLiteRetryAfterFlashTimeout);
  if (shouldRetryLite503) {
    const backoffScheduleMs =
      tier === "free" && mode === "pass2-audit"
        ? skippedFlash37DueToCooldown
          ? [1_200, 2_500]
          : [1_500, 2_500]
        : [1_500];
    for (let rIdx = 0; rIdx < backoffScheduleMs.length; rIdx++) {
      const backoffMs = backoffScheduleMs[rIdx];
      const minRequiredBudgetMs =
        rIdx === 0 && !skippedFlash37DueToCooldown
          ? 10_000
          : backoffMs + 2_500;
      if (deadlineAt - Date.now() <= minRequiredBudgetMs) {
        break;
      }
      await new Promise((resolve) => setTimeout(resolve, backoffMs));
      const nextRetryKeyIdx = findNextAvailableKeyIndex(
        invalidKeyIndexes,
        apiKeys.length,
        currentKeyIdx
      );
      if (nextRetryKeyIdx !== -1) {
        currentKeyIdx = nextRetryKeyIdx;
      }
      const retryKey = apiKeys[currentKeyIdx];
      if (!retryKey) {
        break;
      }
      const retryProvider = resolveInitialProviderForKey(retryKey);
      const retryAttemptStartedAt = Date.now();
      const { endpoint, requestHeaders, providerTag } = buildAttemptTarget(
        all503RetryModel,
        retryKey,
        retryProvider,
        "v1"
      );
      const retryTimeoutMs = Math.min(
        LITE_TIMEOUT_MS,
        Math.max(2_500, deadlineAt - Date.now())
      );
      console.warn(
        redactApiKeys(
          `[ai-analyze] Lite-503 retry#${rIdx + 1}/${backoffScheduleMs.length} mode=${mode} model=${all503RetryModel} key#${currentKeyIdx + 1}/${apiKeys.length} after ${backoffMs}ms backoff`,
          apiKeys
        )
      );
      try {
        const retryRes = await fetchGeminiRequest(
          endpoint,
          requestHeaders,
          retryTimeoutMs,
          undefined
        );
        if (retryRes.ok) {
          modelCooldownUntil.delete(all503RetryModel);
          if (retryKey.startsWith("AQ.")) {
            setCachedAqProvider(retryKey, retryProvider);
          }
          const successOut = await buildGeminiSuccessResponse(
            retryRes,
            all503RetryModel,
            retryAttemptStartedAt
          );
          if (successOut) return successOut;
          attemptErrors.push(`${all503RetryModel}: 502 (respons kosong)`);
          lastError = "AI_EMPTY_RESPONSE";
          lastStatus = 502;
          lastReason = attemptErrors.join(" | ");
          break;
        }
        const { errorStatus, errorMessage, fullErrorMessage, errorReason } =
          await parseGeminiErrorBody(retryRes, apiKeys);
        const rStatus = retryRes.status;
        const retryKeyLabel = apiKeys.length > 1 ? `[key#${currentKeyIdx + 1}]` : "";
        recordDiagnostic(
          formatConciseAttemptError(
            all503RetryModel,
            rStatus,
            errorStatus,
            errorMessage,
            errorReason,
            retryKeyLabel
          ),
          `[${providerTag}] ${all503RetryModel}[key#${currentKeyIdx + 1}/${apiKeys.length}] HTTP ${rStatus}${fullErrorMessage ? ` message="${fullErrorMessage}"` : ""} (lite-503-retry#${rIdx + 1})`
        );
        const summary = formatConciseAttemptError(
          all503RetryModel,
          rStatus,
          errorStatus,
          errorMessage,
          errorReason
        );
        attemptErrors.push(summary);
        lastError = "AI_UPSTREAM_ERROR";
        lastStatus = rStatus === 503 ? 503 : rStatus === 504 ? 504 : 502;
        lastReason = attemptErrors.join(" | ");
        if (rStatus === 503 || rStatus === 504) {
          markModelCooldown(modelCooldownUntil, all503RetryModel);
          continue;
        }
        if (rStatus === 401) {
          invalidKeyIndexes.add(currentKeyIdx);
          if (invalidKeyIndexes.size < apiKeys.length) {
            continue;
          }
        }
        if (rStatus === 429 && apiKeys.length > 1) {
          continue;
        }
        break;
      } catch (retryErr) {
        const isTimeout =
          retryErr instanceof Error &&
          (retryErr.name === "TimeoutError" || retryErr.name === "AbortError");
        if (isTimeout) {
          markModelCooldown(modelCooldownUntil, all503RetryModel);
        }
        const catchEntry = isTimeout
          ? `${all503RetryModel}: Timeout`
          : `${all503RetryModel}: 502 (koneksi gagal)`;
        recordDiagnostic(catchEntry);
        attemptErrors.push(catchEntry);
        lastError = isTimeout ? "AI_TIMEOUT" : "AI_UPSTREAM_ERROR";
        lastStatus = isTimeout ? 504 : 502;
        lastReason = attemptErrors.join(" | ");
      }
    }
  }

  const dedupedModelAttempts: string[] = [];
  for (const entry of attemptErrors) {
    if (!dedupedModelAttempts.includes(entry)) {
      dedupedModelAttempts.push(entry);
    }
  }
  // Pertahankan rincian per-key untuk penolakan key 401/403 (mis. BILLING_DISABLED vs SERVICE_DISABLED),
  // namun untuk kegagalan model/kuota tampilkan 1 ringkasan per model unik agar seluruh rantai model terlihat jelas.
  const finalDiagSource =
    (lastStatus === 401 || lastStatus === 403) &&
    diagnosticTrace.length > dedupedModelAttempts.length
      ? diagnosticTrace
      : dedupedModelAttempts;
  const safeAttemptErrors = finalDiagSource.map((e) => redactApiKeys(e, apiKeys));
  const safeReason = redactApiKeys(
    safeAttemptErrors.length > 0
      ? summarizeConciseFallbackReasons(safeAttemptErrors, Math.max(3, activeModels.length))
      : lastReason,
    apiKeys
  );

  return NextResponse.json(
    {
      error: lastError,
      status: lastStatus,
      reason: safeReason,
      tier,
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
