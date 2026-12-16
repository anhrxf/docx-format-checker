import type { FormatRule } from "../types/format";

export type AiBlueprintRole =
  | "cover"
  | "front_matter_title"
  | "front_matter_body"
  | "toc"
  | "heading1"
  | "heading2"
  | "heading3"
  | "heading4"
  | "body"
  | "list_item"
  | "caption_table"
  | "caption_figure"
  | "table_source"
  | "bibliography"
  | "quote"
  | "code"
  | "skip";

export type AiAlignmentChoice = "left" | "center" | "right" | "justify" | "keep";

export interface AiParagraphInput {
  index: number;
  text: string;
  localRole: string;
  styleId?: string | null;
  styleName?: string;
  isBold?: boolean;
  isCentered?: boolean;
  prevHasPageBreak?: boolean;
  hasSectPr?: boolean;
  isLandscape?: boolean;
  inTable?: boolean;
  hasProtectedMedia?: boolean;
  neighborBefore?: string;
  neighborAfter?: string;
  issueHint?: string;
}

export interface AiContextParagraph {
  index: number;
  text: string;
  localRole: string;
  styleId?: string | null;
}

export function sanitizeContextParagraphs(
  raw: unknown,
  excludeIndices?: Set<number>,
  maxItems = 2,
  maxChars = 200
): AiContextParagraph[] {
  if (!Array.isArray(raw)) return [];
  const out: AiContextParagraph[] = [];
  const seen = new Set<number>();
  for (const item of raw) {
    if (!item || typeof item !== "object") continue;
    const rec = item as Record<string, unknown>;
    if (
      typeof rec.index !== "number" ||
      !Number.isInteger(rec.index) ||
      rec.index < 0 ||
      typeof rec.text !== "string"
    ) {
      continue;
    }
    if (excludeIndices?.has(rec.index) || seen.has(rec.index)) continue;
    const text = rec.text.replace(/\s+/g, " ").trim().slice(0, maxChars);
    if (!text) continue;
    seen.add(rec.index);
    const localRole =
      typeof rec.localRole === "string" && rec.localRole.trim()
        ? rec.localRole.trim().slice(0, 32)
        : "body";
    const styleId =
      typeof rec.styleId === "string" && rec.styleId.trim()
        ? rec.styleId.trim().slice(0, 48)
        : undefined;
    out.push({
      index: rec.index,
      text,
      localRole,
      ...(styleId ? { styleId } : {}),
    });
    if (out.length >= maxItems) break;
  }
  return out;
}

export interface AiActiveRulesSummary {
  presetName: string;
  fontFamily: string;
  bodySizePt: number;
  lineSpacing: number;
  spaceAfterPt: number;
  heading1Align: "center" | "left";
  heading1SizePt: number;
  useRomanFrontMatter: boolean;
  customTemplateActive: boolean;
}

export type AiDocumentRange = [number, number] | null;

export interface AiDocumentMap {
  documentLanguage: "id" | "en" | "mixed";
  coverRange: AiDocumentRange;
  frontMatterRange: AiDocumentRange;
  tocRange: AiDocumentRange;
  bab1StartIndex: number | null;
  bibliographyHeadingIndex: number | null;
  appendixHeadingIndex: number | null;
  chapterIndices: number[];
  detectedProperNouns: string[];
}

export type AiEditorialCategory =
  | "draft_note"
  | "placeholder"
  | "typo"
  | "consistency";

export type AiEditorialSuggestedAction = "delete_paragraph" | "replace_text";

export interface AiEditorialWarning {
  index: number;
  category: AiEditorialCategory;
  snippet: string;
  issue: string;
  suggestion?: string;
  suggestedAction?: AiEditorialSuggestedAction;
  replacementText?: string;
  find?: string;
  replace?: string;
}

export interface AiTextPatch {
  find: string;
  replace: string;
  reason?: string;
}

export interface AiParagraphItalicDecision {
  index: number;
  sourceText?: string;
  role?: AiBlueprintRole;
  pageBreakBefore?: boolean;
  alignment?: AiAlignmentChoice;
  numberingFix?: string;
  textPatches?: AiTextPatch[];
  italicTerms: string[];
  excludeTerms?: string[];
}

export type AiParagraphDecision = AiParagraphItalicDecision;

export interface AiRoleSuggestion {
  index: number;
  suggestedRole: "h1" | "h2" | "h3" | "body" | "caption";
  confidence: "high" | "medium";
}

export interface AiDocumentAnalysis {
  documentLanguage: "id" | "en" | "mixed";
  detectedProperNouns: string[];
  bab1StartIndex: number | null;
  paragraphDecisions: AiParagraphItalicDecision[];
  roleSuggestions: AiRoleSuggestion[];
  documentMap?: AiDocumentMap;
  editorialWarnings?: AiEditorialWarning[];
  source: "ai" | "fallback-local";
  tier?: "free" | "paid";
  requestedModel?: string;
  modelUsed?: string;
  winningModel?: string;
  exhaustedModels?: string[];
  batchesCompleted?: number;
  batchesTotal?: number;
  fallbackOccurred?: boolean;
  warning?: string;
  fallbackReason?: string;
}

export interface AiAppliedSummaryStats {
  headingStructureCount: number;
  pageBreakCount: number;
  numberingFixCount: number;
  typoFixedCount: number;
  foreignItalicCount: number;
  appliedStructureCount?: number;
  appliedPageBreakCount?: number;
  appliedPatchCount?: number;
  appliedItalicCount?: number;
}

export interface AiStatusPillInput {
  source: "ai" | "fallback-local";
  tier?: "free" | "paid";
  requestedModel?: string;
  modelUsed?: string;
  winningModel?: string;
  batchesCompleted?: number;
  batchesTotal?: number;
  fallbackOccurred?: boolean;
  fallbackReason?: string;
  editorialWarnings?: AiEditorialWarning[];
  stats: AiAppliedSummaryStats;
}

export function buildAiStatusPillSummary(
  status: AiStatusPillInput | null
): { tone: "ai" | "fallback"; label: string } | null {
  if (!status) return null;
  if (status.source !== "ai") {
    return {
      tone: "fallback",
      label: `Mode AI tidak tersedia (${
        status.fallbackReason || "Mode AI tidak merespons"
      }). Hasil diproses dengan Mode Standar.`,
    };
  }
  const structureCount =
    status.stats.appliedStructureCount ?? status.stats.headingStructureCount;
  const pageBreakCount =
    status.stats.appliedPageBreakCount ?? status.stats.pageBreakCount;
  const typoPatchCount = status.stats.typoFixedCount;
  const italicCount =
    status.stats.appliedItalicCount ?? status.stats.foreignItalicCount;
  const metricsSummary = `${structureCount} heading/struktur · ${pageBreakCount} page-break${
    status.stats.numberingFixCount > 0
      ? ` · ${status.stats.numberingFixCount} perbaikan penomoran`
      : ""
  } · ${typoPatchCount} typo diperbaiki · ${italicCount} istilah asing EYD · ${
    status.editorialWarnings?.length ?? 0
  } temuan editorial`;

  const hasBatchCounts =
    typeof status.batchesCompleted === "number" &&
    typeof status.batchesTotal === "number";
  const isZeroBatchesCompleted =
    hasBatchCounts &&
    (status.batchesTotal as number) > 0 &&
    status.batchesCompleted === 0;
  const isPartialBatches =
    hasBatchCounts &&
    (status.batchesCompleted as number) > 0 &&
    (status.batchesCompleted as number) < (status.batchesTotal as number);

  if (isZeroBatchesCompleted) {
    const reason = (status.fallbackReason || "").trim();
    const zeroBatchNotice =
      /429|kuota|quota/i.test(reason) || !/(?:503|padat|overload|timeout)/i.test(reason)
        ? "Kuota AI habis (429) · diproses dengan aturan lokal & EYD"
        : /503|padat|overload/i.test(reason)
          ? "Server AI sedang padat (503) · diproses dengan aturan lokal & EYD"
          : "Koneksi AI timeout · diproses dengan aturan lokal & EYD";
    return {
      tone: "fallback",
      label: `${zeroBatchNotice} · ${metricsSummary}`,
    };
  }

  const activeModelName = status.winningModel || status.modelUsed || "gemini";
  const switchedModel = Boolean(
    status.fallbackOccurred &&
      status.requestedModel &&
      status.requestedModel.trim().toLowerCase() !==
        activeModelName.trim().toLowerCase()
  );
  const compactSameModelNote = (() => {
    const reason = (status.fallbackReason || "").trim();
    if (isPartialBatches && /429|kuota|quota/i.test(reason)) {
      return "sebagian batch kena limit 429";
    }
    if (isPartialBatches && /503|padat|overload|unavailable/i.test(reason)) {
      return "sebagian batch server padat";
    }
    if (isPartialBatches && /timeout/i.test(reason)) {
      return "sebagian batch timeout";
    }
    if (isPartialBatches) {
      return "sebagian batch tidak selesai";
    }
    if (!hasBatchCounts && /503|padat|overload|unavailable/i.test(reason)) {
      return "sebagian batch server padat";
    }
    if (!hasBatchCounts && /timeout/i.test(reason)) {
      return "sebagian batch timeout";
    }
    if (hasBatchCounts && !isPartialBatches && /(?:503|padat|overload|unavailable|timeout)/i.test(reason)) {
      return "";
    }
    return /429|kuota|quota/i.test(reason) ? "" : reason;
  })();
  const modelDisplay = switchedModel
    ? `${activeModelName} · fallback dari ${status.requestedModel}: ${
        status.fallbackReason || "dialihkan ke model cadangan"
      }`
    : compactSameModelNote && (isPartialBatches || status.fallbackReason)
    ? `${activeModelName} · ${compactSameModelNote}`
    : activeModelName;
  const partialBatchNote = isPartialBatches
    ? ` · ${status.batchesCompleted}/${status.batchesTotal} batch berhasil`
    : "";
  return {
    tone: isPartialBatches ? "fallback" : "ai",
    label: `Mode AI Aktif (${modelDisplay}) · ${metricsSummary}${partialBatchNote}`,
  };
}

export type SanitizedAiRawResponse = Omit<
  AiDocumentAnalysis,
  | "source"
  | "requestedModel"
  | "modelUsed"
  | "winningModel"
  | "exhaustedModels"
  | "batchesCompleted"
  | "batchesTotal"
  | "warning"
  | "fallbackReason"
  | "fallbackOccurred"
  | "documentMap"
>;

const VALID_DOC_LANGUAGES = new Set(["id", "en", "mixed"]);
const VALID_BLUEPRINT_ROLES = new Set<AiBlueprintRole>([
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
]);
const VALID_ALIGNMENTS = new Set<AiAlignmentChoice>([
  "left",
  "center",
  "right",
  "justify",
  "keep",
]);
const VALID_SUGGESTED_ROLES = new Set([
  "h1",
  "h2",
  "h3",
  "body",
  "caption",
]);
const VALID_CONFIDENCES = new Set(["high", "medium"]);
const VALID_EDITORIAL_CATEGORIES = new Set<AiEditorialCategory>([
  "draft_note",
  "placeholder",
  "typo",
  "consistency",
]);
const VALID_EDITORIAL_ACTIONS = new Set<AiEditorialSuggestedAction>([
  "delete_paragraph",
  "replace_text",
]);

const LATIN_IN_ENGLISH_PAPER_RE =
  /^(?:in\s+(?:situ|vitro|vivo|silico|utero|vacuo|absentia|toto|extenso)|a\s+(?:priori|posteriori|fortiori)|ex\s+(?:ante|post|vivo|officio|nihilo)|per\s+(?:se|capita|diem|annum)|ad\s+(?:hoc|infinitum|nauseam|libitum|valorem)|de\s+(?:facto|jure|novo)|inter\s+alia|mutatis\s+mutandis|ceteris\s+paribus|sine\s+qua\s+non|status\s+quo|prima\s+facie|quid\s+pro\s+quo|pro\s+rata|terra\s+incognita|vis-?[aà]-?vis|vice\s+versa|et\s+al\.?|et\s+cetera|ibid\.?|op\.\s*cit\.?|loc\.\s*cit\.?)$/i;

export function isLatinAcademicTermForEnglishDoc(term: string): boolean {
  const clean = term.replace(/\s+/g, " ").trim();
  if (!clean || clean.length > 40) return false;
  return LATIN_IN_ENGLISH_PAPER_RE.test(clean);
}

const PROTECTED_PATCH_SPAN_RE =
  /https?:\/\/\S+|www\.\S+|\b[0-9a-zA-Z]+\.\.[0-9a-zA-Z*]+|\.\.\.|(?:\.\.[\/\\])+[\w.\-\/\\]*|\b[A-Za-z0-9]+(?:_[A-Za-z0-9]+)+\b|\b[a-z]+[A-Z][A-Za-z0-9]*\b/g;

const PATCH_CODE_OR_NOTATION_RE =
  /\b(?:SELECT|INSERT|UPDATE|DELETE|CREATE|ALTER|DROP|TRUNCATE|WHERE|JOIN|GROUP\s+BY|ORDER\s+BY|PRIMARY\s+KEY|FOREIGN\s+KEY)\b|\b(?:PK|FK)\b|\b\d+\s*:\s*[A-Za-z0-9*]+\b|\b[A-Za-z*]+\s*:\s*\d+\b|\b[0-9a-zA-Z]+\.\.[0-9a-zA-Z*]+\b|[{};]|<=|>=|<>|!=|=>|::/;

const CITATION_SPAN_IN_TEXT_RE =
  /(?:\b[A-Z][A-Za-z.'-]+(?:\s+(?:et\s+al\.?|&|\bdan\b|\band\b)\s*[A-Z][A-Za-z.'-]+){0,2}\s*\(\s*(?:19|20)\d{2}[a-z]?(?:[^()]{0,40})?\)|\([^()]{1,90}\b(?:19|20)\d{2}[a-z]?[^()]{0,30}\)|\[\s*\d+(?:\s*[-–,]\s*\d+)*\s*\])/g;

export function hasHighConfidenceTypoEvidence(
  find: string,
  replace: string
): boolean {
  const cleanFind = find.trim();
  const cleanReplace = replace.trim();
  if (!cleanFind || !cleanReplace || cleanFind === cleanReplace) return false;

  const stripSpacePunct = (s: string) =>
    s.replace(/[\s.,;:!?]+/g, "").toLowerCase();
  if (stripSpacePunct(cleanFind) === stripSpacePunct(cleanReplace)) {
    return true;
  }

  const findTokens = cleanFind.split(/\s+/);
  const replaceTokens = cleanReplace.split(/\s+/);
  if (findTokens.length >= 2 && replaceTokens.length < findTokens.length) {
    for (let i = 0; i < findTokens.length - 1; i++) {
      const w1 = findTokens[i].replace(/[^A-Za-z0-9]/g, "").toLowerCase();
      const w2 = findTokens[i + 1].replace(/[^A-Za-z0-9]/g, "").toLowerCase();
      if (
        w1.length >= 2 &&
        w2.length >= 2 &&
        (w1 === w2 || w1.endsWith(w2) || w2.startsWith(w1) || w2.endsWith(w1))
      ) {
        const collapsed = [
          ...findTokens.slice(0, i),
          w1.length >= w2.length ? findTokens[i] : findTokens[i + 1],
          ...findTokens.slice(i + 2),
        ].join(" ");
        if (collapsed.toLowerCase() === cleanReplace.toLowerCase()) {
          return true;
        }
      }
    }
  }

  return (
    findTokens.length <= 2 &&
    replaceTokens.length <= 2 &&
    computeTokenCharSimilarity(cleanFind, cleanReplace) >= 0.72
  );
}

export function isSafeTextPatch(
  find: string,
  replace: string,
  originalText?: string
): boolean {
  if (typeof find !== "string" || typeof replace !== "string") return false;
  if (!find || !replace || find === replace) return false;
  if (/[\r\n\t]/.test(find) || /[\r\n\t]/.test(replace)) return false;
  if (find.trim().length < 2 || find.length > 80 || replace.length > 100) {
    return false;
  }
  if (
    /https?:\/\/|www\.|@/i.test(find) ||
    /[A-Za-z0-9]+_[A-Za-z0-9]+/.test(find) ||
    /[a-z][A-Z]/.test(find) ||
    /\b[0-9a-zA-Z]+\.\.[0-9a-zA-Z*]+|\.\.\.|(?<![.])\.\.[\/\\]/.test(find) ||
    PATCH_CODE_OR_NOTATION_RE.test(find) ||
    PATCH_CODE_OR_NOTATION_RE.test(replace)
  ) {
    return false;
  }
  if (find.replace(/\D/g, "") !== replace.replace(/\D/g, "")) {
    return false;
  }
  const findWords = find.trim().split(/\s+/);
  const replaceWords = replace.trim().split(/\s+/);
  if (findWords.length > 6 || replaceWords.length > 8) return false;
  if (
    Math.abs(replace.length - find.length) >
    Math.max(8, Math.ceil(find.length * 0.6))
  ) {
    return false;
  }
  if (originalText !== undefined) {
    const matchIdx = originalText.indexOf(find);
    if (matchIdx === -1) return false;
    const matchEnd = matchIdx + find.length;
    PROTECTED_PATCH_SPAN_RE.lastIndex = 0;
    let protMatch: RegExpExecArray | null;
    while ((protMatch = PROTECTED_PATCH_SPAN_RE.exec(originalText)) !== null) {
      const pStart = protMatch.index;
      const pEnd = pStart + protMatch[0].length;
      if (matchIdx < pEnd && matchEnd > pStart) {
        return false;
      }
    }
    CITATION_SPAN_IN_TEXT_RE.lastIndex = 0;
    let citeMatch: RegExpExecArray | null;
    while ((citeMatch = CITATION_SPAN_IN_TEXT_RE.exec(originalText)) !== null) {
      const cStart = citeMatch.index;
      const cEnd = cStart + citeMatch[0].length;
      if (matchIdx < cEnd && matchEnd > cStart) {
        return false;
      }
    }
    if (/^\.{2,}$/.test(find.trim())) {
      PROTECTED_PATCH_SPAN_RE.lastIndex = 0;
      if (PROTECTED_PATCH_SPAN_RE.test(originalText)) {
        return false;
      }
    }
  }
  return true;
}

const EDITORIAL_COMMENTARY_VERB_RE =
  /^(?:periksa|cek|hapus|ganti|ubah|tambahkan|sesuaikan|perlu|gunakan|hindari|pastikan|lengkapi|isi|perhatikan|koreksi|review|check|fix|delete|remove)\b/i;

function computeTokenCharSimilarity(a: string, b: string): number {
  const la = a.toLowerCase().replace(/\s+/g, "");
  const lb = b.toLowerCase().replace(/\s+/g, "");
  if (!la || !lb) return 0;
  const counts = new Map<string, number>();
  for (const ch of la) counts.set(ch, (counts.get(ch) ?? 0) + 1);
  let overlap = 0;
  for (const ch of lb) {
    const left = counts.get(ch) ?? 0;
    if (left > 0) {
      overlap++;
      counts.set(ch, left - 1);
    }
  }
  return (2 * overlap) / (la.length + lb.length);
}

/**
 * Mempromosikan temuan editorial `category === "typo"` yang memiliki kandidat
 * perbaikan jelas & aman menjadi `AiTextPatch` bedah saat Auto-Correct aktif.
 */
export function extractSafeTypoPatchFromWarning(
  warning: AiEditorialWarning,
  originalText: string
): AiTextPatch | null {
  if (!warning || warning.category !== "typo") return null;
  if (warning.suggestedAction === "delete_paragraph") return null;

  if (
    typeof warning.find === "string" &&
    typeof warning.replace === "string" &&
    isSafeTextPatch(warning.find, warning.replace, originalText)
  ) {
    return { find: warning.find, replace: warning.replace, reason: warning.issue };
  }

  if (
    warning.suggestedAction === "replace_text" &&
    typeof warning.replacementText === "string" &&
    isSafeTextPatch(warning.snippet, warning.replacementText, originalText)
  ) {
    return {
      find: warning.snippet,
      replace: warning.replacementText,
      reason: warning.issue,
    };
  }

  if (typeof warning.suggestion === "string") {
    const snip = warning.snippet.trim();
    const sug = warning.suggestion.trim();
    const snipWords = snip.split(/\s+/);
    const sugWords = sug.split(/\s+/);
    if (
      snip.length >= 3 &&
      snip.length <= 45 &&
      sug.length >= 2 &&
      sug.length <= 50 &&
      snip !== sug &&
      snipWords.length <= 3 &&
      sugWords.length <= 3 &&
      Math.abs(snipWords.length - sugWords.length) <= 1 &&
      !EDITORIAL_COMMENTARY_VERB_RE.test(sug) &&
      computeTokenCharSimilarity(snip, sug) >= 0.45 &&
      isSafeTextPatch(snip, sug, originalText)
    ) {
      return { find: snip, replace: sug, reason: warning.issue };
    }
  }

  return null;
}

export function buildAiActiveRulesSummary(
  rule?: FormatRule | null
): AiActiveRulesSummary | undefined {
  if (!rule) return undefined;
  return {
    presetName: rule.name,
    fontFamily: rule.fontFamily,
    bodySizePt: rule.fontSizePt,
    lineSpacing: rule.lineSpacing,
    spaceAfterPt: rule.spaceAfterPt,
    heading1Align: rule.headings.h1Center ? "center" : "left",
    heading1SizePt: rule.headings.h1Pt,
    useRomanFrontMatter: Boolean(rule.pageNumbering?.frontMatterRoman),
    customTemplateActive: Boolean(
      rule.id.startsWith("custom-template-") ||
        rule.badge === "Dari Template" ||
        rule.id === "custom"
    ),
  };
}

export function dedupeEditorialWarnings(
  warnings: AiEditorialWarning[]
): AiEditorialWarning[] {
  const seen = new Set<string>();
  const out: AiEditorialWarning[] = [];
  for (const w of warnings) {
    if (!w || typeof w !== "object") continue;
    if (
      typeof w.index !== "number" ||
      !Number.isInteger(w.index) ||
      w.index < 0 ||
      !VALID_EDITORIAL_CATEGORIES.has(w.category)
    ) {
      continue;
    }
    const snippet = typeof w.snippet === "string"
      ? w.snippet.replace(/\s+/g, " ").trim().slice(0, 140)
      : "";
    const issue = typeof w.issue === "string"
      ? w.issue.replace(/\s+/g, " ").trim().slice(0, 240)
      : "";
    if (!snippet || !issue) continue;
    const suggestion =
      typeof w.suggestion === "string"
        ? w.suggestion.replace(/\s+/g, " ").trim().slice(0, 200)
        : "";
    const suggestedAction = VALID_EDITORIAL_ACTIONS.has(
      w.suggestedAction as AiEditorialSuggestedAction
    )
      ? w.suggestedAction
      : undefined;
    const replacementText =
      suggestedAction === "replace_text" &&
      typeof w.replacementText === "string" &&
      w.replacementText.trim().length > 0
        ? w.replacementText.trim().slice(0, 1800)
        : undefined;
    const find =
      typeof w.find === "string" && w.find.trim().length > 0
        ? w.find.slice(0, 120)
        : undefined;
    const replace =
      typeof w.replace === "string" && w.replace.trim().length > 0
        ? w.replace.slice(0, 140)
        : undefined;
    const dedupeKey = `${w.index}:${w.category}:${snippet.toLowerCase().slice(0, 48)}:${issue.toLowerCase().slice(0, 60)}`;
    if (seen.has(dedupeKey)) continue;
    seen.add(dedupeKey);
    out.push({
      index: w.index,
      category: w.category,
      snippet,
      issue,
      ...(suggestion ? { suggestion } : {}),
      ...(suggestedAction ? { suggestedAction } : {}),
      ...(replacementText ? { replacementText } : {}),
      ...(find ? { find } : {}),
      ...(replace ? { replace } : {}),
    });
  }
  return out;
}

function sanitizeOptionalIndex(
  raw: unknown,
  allowedIndices?: Set<number>
): number | null {
  if (
    typeof raw !== "number" ||
    !Number.isInteger(raw) ||
    raw < 0 ||
    (allowedIndices && !allowedIndices.has(raw))
  ) {
    return null;
  }
  return raw;
}

function sanitizeDocumentRange(
  raw: unknown,
  maxAllowedIndex?: number
): AiDocumentRange {
  if (!Array.isArray(raw) || raw.length !== 2) return null;
  const [start, end] = raw;
  if (
    typeof start !== "number" ||
    typeof end !== "number" ||
    !Number.isInteger(start) ||
    !Number.isInteger(end) ||
    start < 0 ||
    end < start
  ) {
    return null;
  }
  if (maxAllowedIndex !== undefined && end > maxAllowedIndex) {
    return null;
  }
  return [start, end];
}

export function sanitizeRawAiDocumentMap(
  raw: unknown,
  allowedIndices?: Set<number>,
  maxAllowedIndex?: number
): AiDocumentMap {
  const obj =
    raw && typeof raw === "object" ? (raw as Record<string, unknown>) : {};
  const rawLang =
    typeof obj.documentLanguage === "string"
      ? obj.documentLanguage.trim().toLowerCase()
      : "id";
  const documentLanguage: AiDocumentMap["documentLanguage"] =
    VALID_DOC_LANGUAGES.has(rawLang)
      ? (rawLang as AiDocumentMap["documentLanguage"])
      : "id";

  let inferredMax = maxAllowedIndex;
  if (inferredMax === undefined && allowedIndices && allowedIndices.size > 0) {
    inferredMax = -1;
    for (const idx of allowedIndices) {
      if (idx > inferredMax) inferredMax = idx;
    }
  }

  const chapterIndices: number[] = [];
  if (Array.isArray(obj.chapterIndices)) {
    const seen = new Set<number>();
    for (const item of obj.chapterIndices) {
      const valid = sanitizeOptionalIndex(item, allowedIndices);
      if (valid !== null && !seen.has(valid)) {
        seen.add(valid);
        chapterIndices.push(valid);
      }
    }
    chapterIndices.sort((a, b) => a - b);
  }

  return {
    documentLanguage,
    coverRange: sanitizeDocumentRange(obj.coverRange, inferredMax),
    frontMatterRange: sanitizeDocumentRange(obj.frontMatterRange, inferredMax),
    tocRange: sanitizeDocumentRange(obj.tocRange, inferredMax),
    bab1StartIndex: sanitizeOptionalIndex(obj.bab1StartIndex, allowedIndices),
    bibliographyHeadingIndex: sanitizeOptionalIndex(
      obj.bibliographyHeadingIndex,
      allowedIndices
    ),
    appendixHeadingIndex: sanitizeOptionalIndex(
      obj.appendixHeadingIndex,
      allowedIndices
    ),
    chapterIndices,
    detectedProperNouns: cleanStringArray(obj.detectedProperNouns, 120, 120),
  };
}

/**
 * Mengizinkan AI melakukan perbaikan spasi mekanis pada penomoran/judul (mis. "BAB IITINJAUAN" -> "BAB II TINJAUAN",
 * "1.1Latar Belakang" -> "1.1 Latar Belakang") TANPA boleh mengubah huruf, angka, atau isi kalimat pengguna.
 */
export function isSafeMechanicalNumberingFix(
  originalText: string,
  proposedText: string
): boolean {
  const orig = originalText.replace(/\s+/g, " ").trim();
  const fix = proposedText.replace(/\s+/g, " ").trim();
  if (!orig || !fix || orig === fix) return false;
  if (fix.length > 220 || Math.abs(fix.length - orig.length) > 8) return false;

  const stripSpacingAndNumDots = (val: string) =>
    val.replace(/[\s.]+/g, "").toLowerCase();
  return stripSpacingAndNumDots(orig) === stripSpacingAndNumDots(fix);
}

function cleanStringArray(raw: unknown, maxItemLen = 140, maxItems = 120): string[] {
  if (!Array.isArray(raw)) return [];
  const seen = new Set<string>();
  const out: string[] = [];
  for (const item of raw) {
    if (typeof item !== "string") continue;
    const trimmed = item.replace(/\s+/g, " ").trim();
    if (!trimmed || trimmed.length > maxItemLen) continue;
    const key = trimmed.toLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    out.push(trimmed);
    if (out.length >= maxItems) break;
  }
  return out;
}

/**
 * Memvalidasi dan menormalkan JSON mentah dari AI agar selalu memenuhi kontrak skema.
 */
export function sanitizeRawAiResponse(
  raw: unknown,
  allowedIndices?: Set<number>,
  originalTextByIndex?: Map<number, string>
): SanitizedAiRawResponse {
  const obj =
    raw && typeof raw === "object" ? (raw as Record<string, unknown>) : {};

  const rawLang =
    typeof obj.documentLanguage === "string"
      ? obj.documentLanguage.trim().toLowerCase()
      : "id";
  const documentLanguage: AiDocumentAnalysis["documentLanguage"] =
    VALID_DOC_LANGUAGES.has(rawLang)
      ? (rawLang as AiDocumentAnalysis["documentLanguage"])
      : "id";

  const detectedProperNouns = cleanStringArray(obj.detectedProperNouns, 120, 120);

  let bab1StartIndex: number | null = null;
  if (
    typeof obj.bab1StartIndex === "number" &&
    Number.isInteger(obj.bab1StartIndex) &&
    obj.bab1StartIndex >= 0 &&
    (!allowedIndices || allowedIndices.has(obj.bab1StartIndex))
  ) {
    bab1StartIndex = obj.bab1StartIndex;
  }

  const isEnglishDoc = documentLanguage === "en";
  const paragraphDecisions: AiParagraphItalicDecision[] = [];
  if (Array.isArray(obj.paragraphDecisions)) {
    for (const entry of obj.paragraphDecisions) {
      if (!entry || typeof entry !== "object") continue;
      const rec = entry as Record<string, unknown>;
      const index = rec.index;
      if (
        typeof index !== "number" ||
        !Number.isInteger(index) ||
        index < 0 ||
        (allowedIndices && !allowedIndices.has(index))
      ) {
        continue;
      }

      const rawRole = typeof rec.role === "string" ? rec.role.trim() : "";
      const role = VALID_BLUEPRINT_ROLES.has(rawRole as AiBlueprintRole)
        ? (rawRole as AiBlueprintRole)
        : undefined;

      const pageBreakBefore =
        typeof rec.pageBreakBefore === "boolean" ? rec.pageBreakBefore : undefined;

      const rawAlign = typeof rec.alignment === "string" ? rec.alignment.trim() : "";
      const alignment = VALID_ALIGNMENTS.has(rawAlign as AiAlignmentChoice)
        ? (rawAlign as AiAlignmentChoice)
        : undefined;

      let numberingFix: string | undefined;
      const origText = originalTextByIndex?.get(index);
      if (typeof rec.numberingFix === "string") {
        const cleanedFix = rec.numberingFix.replace(/\s+/g, " ").trim();
        if (
          cleanedFix &&
          cleanedFix.length <= 220 &&
          (origText === undefined || isSafeMechanicalNumberingFix(origText, cleanedFix))
        ) {
          numberingFix = cleanedFix;
        }
      }

      const textPatches: AiTextPatch[] = [];
      if (Array.isArray(rec.textPatches)) {
        const seenPatch = new Set<string>();
        for (const pEntry of rec.textPatches) {
          if (!pEntry || typeof pEntry !== "object") continue;
          const pRec = pEntry as Record<string, unknown>;
          const find = typeof pRec.find === "string" ? pRec.find : "";
          const replace = typeof pRec.replace === "string" ? pRec.replace : "";
          if (!isSafeTextPatch(find, replace, origText)) continue;
          const pKey = `${find}\u0000${replace}`;
          if (seenPatch.has(pKey)) continue;
          seenPatch.add(pKey);
          const reason =
            typeof pRec.reason === "string" && pRec.reason.trim()
              ? pRec.reason.replace(/\s+/g, " ").trim().slice(0, 120)
              : undefined;
          textPatches.push({ find, replace, ...(reason ? { reason } : {}) });
          if (textPatches.length >= 12) break;
        }
      }

      const rawItalicTerms = cleanStringArray(rec.italicTerms, 160, 40);
      const italicTerms = isEnglishDoc
        ? rawItalicTerms.filter((term) => isLatinAcademicTermForEnglishDoc(term))
        : rawItalicTerms;
      const excludeTerms = isEnglishDoc ? [] : cleanStringArray(rec.excludeTerms, 120, 30);

      if (
        italicTerms.length === 0 &&
        excludeTerms.length === 0 &&
        !role &&
        pageBreakBefore === undefined &&
        !alignment &&
        !numberingFix &&
        textPatches.length === 0
      ) {
        continue;
      }

      paragraphDecisions.push({
        index,
        ...(role ? { role } : {}),
        ...(pageBreakBefore !== undefined ? { pageBreakBefore } : {}),
        ...(alignment ? { alignment } : {}),
        ...(numberingFix ? { numberingFix } : {}),
        ...(textPatches.length > 0 ? { textPatches } : {}),
        italicTerms,
        ...(excludeTerms.length > 0 ? { excludeTerms } : {}),
      });
    }
  }

  const roleSuggestions: AiRoleSuggestion[] = [];
  if (!isEnglishDoc && Array.isArray(obj.roleSuggestions)) {
    for (const entry of obj.roleSuggestions) {
      if (!entry || typeof entry !== "object") continue;
      const rec = entry as Record<string, unknown>;
      const index = rec.index;
      if (
        typeof index !== "number" ||
        !Number.isInteger(index) ||
        index < 0 ||
        (allowedIndices && !allowedIndices.has(index))
      ) {
        continue;
      }
      const role =
        typeof rec.suggestedRole === "string" ? rec.suggestedRole.trim() : "";
      const conf =
        typeof rec.confidence === "string" ? rec.confidence.trim() : "";
      if (!VALID_SUGGESTED_ROLES.has(role) || !VALID_CONFIDENCES.has(conf)) {
        continue;
      }
      roleSuggestions.push({
        index,
        suggestedRole: role as AiRoleSuggestion["suggestedRole"],
        confidence: conf as AiRoleSuggestion["confidence"],
      });
    }
  }

  const rawEditorialWarnings: AiEditorialWarning[] = [];
  if (Array.isArray(obj.editorialWarnings)) {
    for (const entry of obj.editorialWarnings) {
      if (!entry || typeof entry !== "object") continue;
      const rec = entry as Record<string, unknown>;
      const index = rec.index;
      if (
        typeof index !== "number" ||
        !Number.isInteger(index) ||
        index < 0 ||
        (allowedIndices && !allowedIndices.has(index))
      ) {
        continue;
      }
      const rawCat =
        typeof rec.category === "string" ? rec.category.trim() : "";
      if (!VALID_EDITORIAL_CATEGORIES.has(rawCat as AiEditorialCategory)) {
        continue;
      }
      const snippet =
        typeof rec.snippet === "string" ? rec.snippet.trim() : "";
      const issue = typeof rec.issue === "string" ? rec.issue.trim() : "";
      if (!snippet || !issue) continue;
      const suggestion =
        typeof rec.suggestion === "string" ? rec.suggestion.trim() : "";
      const rawAction =
        typeof rec.suggestedAction === "string" ? rec.suggestedAction.trim() : "";
      const suggestedAction = VALID_EDITORIAL_ACTIONS.has(
        rawAction as AiEditorialSuggestedAction
      )
        ? (rawAction as AiEditorialSuggestedAction)
        : undefined;
      const replacementText =
        suggestedAction === "replace_text" &&
        typeof rec.replacementText === "string" &&
        rec.replacementText.trim()
          ? rec.replacementText.trim()
          : undefined;
      const find =
        typeof rec.find === "string" && rec.find.trim()
          ? rec.find.trim()
          : undefined;
      const replace =
        typeof rec.replace === "string" && rec.replace.trim()
          ? rec.replace.trim()
          : undefined;
      rawEditorialWarnings.push({
        index,
        category: rawCat as AiEditorialCategory,
        snippet,
        issue,
        ...(suggestion ? { suggestion } : {}),
        ...(suggestedAction ? { suggestedAction } : {}),
        ...(replacementText ? { replacementText } : {}),
        ...(find ? { find } : {}),
        ...(replace ? { replace } : {}),
      });
    }
  }
  const editorialWarnings = dedupeEditorialWarnings(rawEditorialWarnings);

  return {
    documentLanguage,
    detectedProperNouns,
    bab1StartIndex,
    paragraphDecisions,
    roleSuggestions,
    ...(editorialWarnings.length > 0 ? { editorialWarnings } : {}),
  };
}

/**
 * Prunes expired per-IP request logs, enforces an upper tracked-IP cap (evicting oldest entries),
 * and checks/records a single sliding-window rate-limit attempt.
 */
export function recordRateLimitAttempt(
  ipLog: Map<string, number[]>,
  ip: string,
  now: number,
  windowMs: number,
  maxRequests: number,
  maxTrackedIps = 2_000
): { allowed: boolean; retryAfterSec?: number } {
  const cutoff = now - windowMs;
  for (const [trackedIp, timestamps] of ipLog) {
    if (timestamps.every((ts) => ts <= cutoff)) {
      ipLog.delete(trackedIp);
    }
  }

  const history = (ipLog.get(ip) ?? []).filter((ts) => ts > cutoff);
  if (history.length >= maxRequests) {
    const oldest = history[0] ?? now;
    const retryAfterSec = Math.max(
      1,
      Math.ceil((oldest + windowMs - now) / 1000)
    );
    ipLog.delete(ip);
    ipLog.set(ip, history);
    while (ipLog.size > maxTrackedIps) {
      const oldestKey = ipLog.keys().next().value;
      if (oldestKey === undefined) break;
      ipLog.delete(oldestKey);
    }
    return { allowed: false, retryAfterSec };
  }

  history.push(now);
  ipLog.delete(ip);
  ipLog.set(ip, history);
  while (ipLog.size > maxTrackedIps) {
    const oldestKey = ipLog.keys().next().value;
    if (oldestKey === undefined) break;
    ipLog.delete(oldestKey);
  }
  return { allowed: true };
}

export const MODEL_OVERLOAD_COOLDOWN_MS = 60_000;
export const MAX_TRACKED_COOLDOWN_MODELS = 32;
export const modelCooldownUntil = new Map<string, number>();

export function pruneExpiredModelCooldowns(
  cooldownMap: Map<string, number>,
  now = Date.now(),
  maxTracked = MAX_TRACKED_COOLDOWN_MODELS
): void {
  for (const [modelKey, until] of cooldownMap) {
    if (!Number.isFinite(until) || until <= now) {
      cooldownMap.delete(modelKey);
    }
  }
  while (cooldownMap.size > maxTracked) {
    const oldestKey = cooldownMap.keys().next().value;
    if (oldestKey === undefined) break;
    cooldownMap.delete(oldestKey);
  }
}

export function markModelCooldown(
  cooldownMap: Map<string, number>,
  model: string,
  now = Date.now(),
  cooldownMs = MODEL_OVERLOAD_COOLDOWN_MS,
  maxTracked = MAX_TRACKED_COOLDOWN_MODELS
): void {
  const key = model.trim().toLowerCase();
  if (!key) return;
  pruneExpiredModelCooldowns(cooldownMap, now, maxTracked);
  cooldownMap.delete(key);
  cooldownMap.set(key, now + Math.max(1_000, cooldownMs));
  while (cooldownMap.size > maxTracked) {
    const oldestKey = cooldownMap.keys().next().value;
    if (oldestKey === undefined) break;
    cooldownMap.delete(oldestKey);
  }
}

export function orderModelsWithCooldown(
  cooldownMap: Map<string, number>,
  models: string[],
  now = Date.now()
): { ordered: string[]; cooled: string[] } {
  pruneExpiredModelCooldowns(cooldownMap, now);
  const healthy: string[] = [];
  const cooled: string[] = [];
  for (const m of models) {
    const until = cooldownMap.get(m.toLowerCase()) ?? 0;
    if (until > now) {
      cooled.push(m);
    } else {
      healthy.push(m);
    }
  }
  const orderedCooled =
    healthy.length === 0 && cooled.length > 1
      ? [...cooled].sort((a, b) => {
          const aLite = /-lite(?:-|$)/i.test(a) ? 0 : 1;
          const bLite = /-lite(?:-|$)/i.test(b) ? 0 : 1;
          return aLite - bLite;
        })
      : cooled;
  return { ordered: [...healthy, ...orderedCooled], cooled };
}
