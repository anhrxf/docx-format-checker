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
  styleName?: string;
  isBold?: boolean;
  isCentered?: boolean;
}

export interface AiParagraphItalicDecision {
  index: number;
  role?: AiBlueprintRole;
  pageBreakBefore?: boolean;
  alignment?: AiAlignmentChoice;
  numberingFix?: string;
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
  source: "ai" | "fallback-local";
  modelUsed?: string;
  warning?: string;
  fallbackReason?: string;
}

export type SanitizedAiRawResponse = Omit<
  AiDocumentAnalysis,
  "source" | "modelUsed" | "warning" | "fallbackReason"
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
      if (typeof rec.numberingFix === "string") {
        const cleanedFix = rec.numberingFix.replace(/\s+/g, " ").trim();
        const origText = originalTextByIndex?.get(index);
        if (
          cleanedFix &&
          cleanedFix.length <= 220 &&
          (origText === undefined || isSafeMechanicalNumberingFix(origText, cleanedFix))
        ) {
          numberingFix = cleanedFix;
        }
      }

      const italicTerms = isEnglishDoc ? [] : cleanStringArray(rec.italicTerms, 160, 40);
      const excludeTerms = isEnglishDoc ? [] : cleanStringArray(rec.excludeTerms, 120, 30);

      if (
        italicTerms.length === 0 &&
        excludeTerms.length === 0 &&
        !role &&
        pageBreakBefore === undefined &&
        !alignment &&
        !numberingFix
      ) {
        continue;
      }

      paragraphDecisions.push({
        index,
        ...(role ? { role } : {}),
        ...(pageBreakBefore !== undefined ? { pageBreakBefore } : {}),
        ...(alignment ? { alignment } : {}),
        ...(numberingFix ? { numberingFix } : {}),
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

  return {
    documentLanguage,
    detectedProperNouns,
    bab1StartIndex,
    paragraphDecisions,
    roleSuggestions,
  };
}
